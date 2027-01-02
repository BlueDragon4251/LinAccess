#Requires -Version 5.1
<#
  Optional Windows/Access metadata exporter for LinAccess.
  Runs only on Windows with Microsoft Access installed. Original database is
  copied to a fresh temporary folder before COM opens it; source is never edited.
  Access.SaveAsText is an undocumented/unsupported compatibility mechanism on
  some versions; every failure is written to the manifest.

  Usage:
  powershell.exe -NoProfile -File .\Export-LinAccessBridge.ps1 `
    -DatabasePath "C:\Data\Kunden.accdb" -OutputDirectory "C:\Data\LinAccessExport"

  Explicit Access 2003 selection (only if registered on Windows):
    -AccessProgId Access.Application.11 -RequiredAccessMajorVersion 11
#>
param(
    [Parameter(Mandatory = $true)][string]$DatabasePath,
    [Parameter(Mandatory = $true)][string]$OutputDirectory,
    [ValidatePattern('^Access\.Application(\.\d+)?$')][string]$AccessProgId = 'Access.Application',
    [ValidateRange(0, 99)][int]$RequiredAccessMajorVersion = 0,
    [switch]$MacrosOnly,
    [switch]$IncludeQueryMetadata,
    [switch]$IncludeReportMetadata,
    [switch]$ReportMetadataOnly,
    [string[]]$ReportNames
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ($MacrosOnly -and ($IncludeReportMetadata -or $ReportMetadataOnly)) { throw 'Report metadata requires the corresponding report source export.' }
if ($ReportMetadataOnly -and $IncludeQueryMetadata) { throw 'Report-only metadata cannot include query metadata.' }
if ($ReportMetadataOnly) { $IncludeReportMetadata = $true }
if ($PSBoundParameters.ContainsKey('ReportNames')) {
    if (!$ReportMetadataOnly -or !$ReportNames) { throw 'ReportNames requires a nonempty report-only selection.' }
    $selectedNames = @{}
    foreach ($name in $ReportNames) {
        if ([string]::IsNullOrWhiteSpace($name) -or $selectedNames.ContainsKey($name)) { throw 'Empty or duplicate report selection.' }
        $selectedNames[$name] = $true
    }
}
$access = $null
$accessVersion = ''
$database = $null
$scratch = $null
$source = (Resolve-Path -LiteralPath $DatabasePath -ErrorAction Stop).ProviderPath
if (-not (Test-Path -LiteralPath $source -PathType Leaf)) {
    throw 'Access source is not a file.'
}
$suffix = [IO.Path]::GetExtension($source).ToLowerInvariant()
if ($suffix -notin @('.accdb', '.mdb')) {
    throw 'Only .mdb and .accdb sources are accepted.'
}
$destination = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $destination) {
    if ((Get-ChildItem -LiteralPath $destination -Force | Select-Object -First 1)) {
        throw 'Output directory must be empty. Existing files will not be overwritten.'
    }
} else {
    New-Item -ItemType Directory -Path $destination -Force | Out-Null
}
$artifactDir = Join-Path $destination 'objects'
New-Item -ItemType Directory -Path $artifactDir -Force | Out-Null

$script:entries = New-Object 'System.Collections.Generic.List[object]'
$script:counter = 0
$originalHash = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash

function New-ArtifactPath([string]$kind, [string]$extension) {
    $script:counter++
    $basename = '{0:d6}_{1}{2}' -f $script:counter, $kind, $extension
    return [pscustomobject]@{
        relative = ('objects/' + $basename)
        absolute = (Join-Path $artifactDir $basename)
    }
}

function Add-Entry([string]$kind, [string]$name, [string]$status,
                   [string]$format, [string]$file, [string]$detail) {
    $digest = ''
    if (-not [string]::IsNullOrEmpty($file)) {
        $fullPath = Join-Path $destination ($file.Replace('/', [IO.Path]::DirectorySeparatorChar))
        if (Test-Path -LiteralPath $fullPath -PathType Leaf) {
            $digest = (Get-FileHash -LiteralPath $fullPath -Algorithm SHA256).Hash.ToLowerInvariant()
        }
    }
    $script:entries.Add([pscustomobject]@{
        kind   = $kind
        name   = $name
        status = $status
        format = $format
        file   = $file
        sha256 = $digest
        detail = $detail
    })
}

function Export-SaveAsText([string]$kind, [int]$accessType, [string]$name) {
    $target = New-ArtifactPath $kind '.txt'
    try {
        # Access object type constants: acQuery=1, acForm=2, acReport=3, acMacro=4, acModule=5.
        $script:access.SaveAsText($accessType, $name, $target.absolute)
        if (-not (Test-Path -LiteralPath $target.absolute -PathType Leaf) -or
            (Get-Item -LiteralPath $target.absolute).Length -eq 0) {
            throw 'SaveAsText returned without producing a nonempty file.'
        }
        Add-Entry $kind $name 'source_only' 'access-saveastext' $target.relative ''
    } catch {
        Add-Entry $kind $name 'failed' 'access-saveastext' '' ('HRESULT ' + [string]$_.Exception.HResult)
    }
}

# GroupLevel is an indexed COM property. Some Access versions/objects reject
# the PowerShell adapted call; retry only the same read via IDispatch property
# access. Capture which operation failed without interpreting an error as an
# absent level or substituting a default. No setters or VBA Eval are used.
function Read-ReportGroupSlot($Report, [int]$Index) {
    $directFailure = $null
    $dispatchFailure = $null
    foreach ($accessor in @('direct', 'dispatch', 'reflection')) {
        $level = $null
        $stage = 'GroupLevel'
        try {
            if ($accessor -eq 'direct') {
                $level = $Report.GroupLevel($Index)
            } elseif ($accessor -eq 'dispatch') {
                # Use the explicit COM property getter, as proven for
                # Controls on Access 11 reports. GroupLevel's Long index is
                # deliberately kept as Int32; success must still be observed.
                $level = [System.__ComObject].InvokeMember('GroupLevel', [Reflection.BindingFlags]::GetProperty,
                    $null, $Report, [object[]]@([int]$Index))
            } else {
                $level = $Report.GetType().InvokeMember('GroupLevel', [Reflection.BindingFlags]::GetProperty,
                    $null, $Report, [object[]]@($Index))
            }
            if ($null -eq $level) { throw 'GroupLevel returned Null.' }
            $values = @{}
            foreach ($stage in @('ControlSource','SortOrder','GroupHeader','GroupFooter','GroupOn','GroupInterval','KeepTogether')) {
                if ($accessor -eq 'direct') { $value = $level.$stage }
                elseif ($accessor -eq 'dispatch') {
                    $value = [System.__ComObject].InvokeMember($stage, [Reflection.BindingFlags]::GetProperty,
                        $null, $level, $null)
                }
                else {
                    $value = $level.GetType().InvokeMember($stage, [Reflection.BindingFlags]::GetProperty,
                        $null, $level, [object[]]@())
                }
                if ($null -eq $value -or $value -is [DBNull]) { throw 'A required GroupLevel property returned Null.' }
                $values[$stage] = $value
            }
            $stage = 'conversion'
            return [pscustomobject]@{
                index = $Index
                status = 'read'
                control_source = [string]$values.ControlSource
                sort_order = [bool]$values.SortOrder
                group_header = [bool]$values.GroupHeader
                group_footer = [bool]$values.GroupFooter
                group_on = [int]$values.GroupOn
                group_interval = [int]$values.GroupInterval
                keep_together = [int]$values.KeepTogether
                accessor = $accessor
            }
        } catch {
            $exception = $_.Exception
            while ($null -ne $exception.InnerException) { $exception = $exception.InnerException }
            if ($accessor -eq 'direct') {
                $directFailure = @{ stage = $stage; hresult = [int]$exception.HResult }
            } elseif ($accessor -eq 'dispatch') {
                $dispatchFailure = @{ stage = $stage; hresult = [int]$exception.HResult }
            } else {
                return [pscustomobject]@{
                    index = $Index; status = 'unavailable'; hresult = [int]$exception.HResult
                    stage = $stage; accessor = $accessor
                    direct_stage = $directFailure.stage; direct_hresult = $directFailure.hresult
                    dispatch_stage = $dispatchFailure.stage; dispatch_hresult = $dispatchFailure.hresult
                }
            }
        } finally {
            if ($null -ne $level -and [Runtime.InteropServices.Marshal]::IsComObject($level)) {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($level)
            }
        }
    }
}

# Opt-in only: inspect a report in hidden Design view, never preview, print,
# execute its RecordSource, change properties or save the temporary design.
function Export-ReportMetadata([string]$name, [string]$reportHash) {
    $target = New-ArtifactPath 'report_metadata' '.json'
    $report = $null
    $opened = $false
    $levels = New-Object 'System.Collections.Generic.List[object]'
    try {
        if ([bool]$script:access.CurrentProject.AllReports.Item($name).IsLoaded) {
            throw 'Report was already loaded; design metadata not inspected.'
        }
        # acViewDesign=1; acHidden=1. AutomationSecurity was verified before opening the copy.
        $script:access.DoCmd.OpenReport($name, 1, '', '', 1)
        $opened = $true
        $report = $script:access.Reports.Item($name)
        for ($index = 0; $index -lt 10; $index++) {
            $levels.Add((Read-ReportGroupSlot $report $index))
        }
    } catch {
        Add-Entry 'report_metadata' $name 'failed' 'access-report-design-metadata' '' ('HRESULT ' + [string]$_.Exception.HResult)
        return
    } finally {
        if ($null -ne $report) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($report) }
        if ($opened) { $script:access.DoCmd.Close(3, $name, 2) } # acReport, acSaveNo
    }
    $payload = [ordered]@{
        format = 'linaccess-access-report-groups-v1'
        source_sha256 = $originalHash.ToLowerInvariant()
        report_sha256 = $reportHash
        report_name = $name
        view = 'design'
        levels = @($levels.ToArray())
    }
    [IO.File]::WriteAllText($target.absolute, (ConvertTo-Json -InputObject $payload -Depth 6),
        (New-Object Text.UTF8Encoding($false)))
    Add-Entry 'report_metadata' $name 'metadata_only' 'access-report-design-metadata' $target.relative ''
}

function Export-Query([string]$name, [string]$sql) {
    $target = New-ArtifactPath 'query' '.sql'
    try {
        [IO.File]::WriteAllText($target.absolute, $sql, (New-Object System.Text.UTF8Encoding($false)))
        Add-Entry 'query' $name 'source_only' 'access-query-sql' $target.relative ''
    } catch {
        Add-Entry 'query' $name 'failed' 'access-query-sql' '' $_.Exception.Message
    }
}


# Read existing metadata only. No recordset, action query or VBA is invoked.
function Get-MetadataFailure($record, [string]$stage) {
    $exception = $record.Exception
    while ($null -ne $exception.InnerException) { $exception = $exception.InnerException }
    return [pscustomobject]@{
        stage = $stage
        hresult = [int]$exception.HResult
        exception_type = $exception.GetType().FullName
    }
}

function Export-QueryMetadata {
    $records = New-Object 'System.Collections.Generic.List[object]'
    $externalTables = $false
    foreach ($table in $script:database.TableDefs) {
        # dbAttachedTable/dbAttachedODBC; never read/export connection strings.
        if (([long]$table.Attributes -band 1610612736) -ne 0) { $externalTables = $true }
    }
    foreach ($query in $script:database.QueryDefs) {
        $failures = New-Object 'System.Collections.Generic.List[object]'
        $fields = New-Object 'System.Collections.Generic.List[object]'
        $parameters = New-Object 'System.Collections.Generic.List[object]'
        $entry = [ordered]@{
            name = [string]$query.Name
            status = 'metadata_only'
            query_type = $null
            sql_sha256 = ''
            fields = @()
            parameters = @()
            failures = @()
        }
        try {
            $entry.query_type = [int]$query.Type
            $sqlBytes = [Text.Encoding]::UTF8.GetBytes([string]$query.SQL)
            $hash = [Security.Cryptography.SHA256]::Create()
            try { $entry.sql_sha256 = ([BitConverter]::ToString($hash.ComputeHash($sqlBytes))).Replace('-', '').ToLowerInvariant() }
            finally { $hash.Dispose() }
            # Action queries and external sources are classified without opening
            # them. Field/parameter inspection remains metadata only.
            if ($externalTables -or $entry.query_type -notin @(0, 16, 128)) {
                $entry.status = 'not_inspected_nonlocal_or_action'
            } else {
                for ($parameterIndex = 0; $parameterIndex -lt [int]$query.Parameters.Count; $parameterIndex++) {
                    $parameter = $query.Parameters.Item($parameterIndex)
                    try {
                        $parameters.Add([pscustomobject]@{
                            name = [string]$parameter.Name
                            dao_type = [int]$parameter.Type
                        })
                    } catch { $failures.Add((Get-MetadataFailure $_ 'parameter')) }
                }
                for ($fieldIndex = 0; $fieldIndex -lt [int]$query.Fields.Count; $fieldIndex++) {
                    $field = $query.Fields.Item($fieldIndex)
                    try {
                        $item = [ordered]@{
                            name = [string]$field.Name
                            dao_type = [int]$field.Type
                            size = [int]$field.Size
                            source_table = $null
                            source_field = $null
                        }
                        try { $item.source_table = [string]$field.SourceTable }
                        catch { $failures.Add((Get-MetadataFailure $_ 'field_source_table')) }
                        try { $item.source_field = [string]$field.SourceField }
                        catch { $failures.Add((Get-MetadataFailure $_ 'field_source_field')) }
                        $fields.Add([pscustomobject]$item)
                    } catch { $failures.Add((Get-MetadataFailure $_ 'field')) }
                }
                if ($failures.Count -gt 0) { $entry.status = 'partial_metadata' }
            }
        } catch {
            $entry.status = 'failed'
            $failures.Add((Get-MetadataFailure $_ 'query'))
        }
        $entry.fields = @($fields.ToArray())
        $entry.parameters = @($parameters.ToArray())
        $entry.failures = @($failures.ToArray())
        $records.Add([pscustomobject]$entry)
    }
    $target = New-ArtifactPath 'query_metadata' '.json'
    $payload = [ordered]@{
        format = 'linaccess-access-query-fields-v1'
        records_executed = $false
        original_vba_requested = $false
        queries = @($records.ToArray())
    }
    [IO.File]::WriteAllText($target.absolute, (ConvertTo-Json -InputObject $payload -Depth 10),
        (New-Object Text.UTF8Encoding($false)))
    Add-Entry 'query_metadata' '(DAO query fields)' 'metadata_only' 'access-dao-field-metadata' $target.relative ''
}

try {
    $scratch = Join-Path ([IO.Path]::GetTempPath()) ('linaccess-bridge-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $scratch | Out-Null
    $workingCopy = Join-Path $scratch ('access-copy' + $suffix)
    Copy-Item -LiteralPath $source -Destination $workingCopy -ErrorAction Stop
    if ((Get-FileHash -LiteralPath $workingCopy -Algorithm SHA256).Hash -ne $originalHash) {
        throw 'The working copy does not match the source fingerprint. No database was opened.'
    }

    try {
        $access = New-Object -ComObject $AccessProgId -ErrorAction Stop
    } catch {
        throw ('Microsoft Access COM automation is unavailable for ' + $AccessProgId +
            '. Check whether that version is registered on this Windows PC. ' + $_.Exception.Message)
    }
    $accessVersion = [string]$access.Version
    if ($RequiredAccessMajorVersion -gt 0) {
        $actualMajor = [int]($accessVersion.Split('.')[0])
        if ($actualMajor -ne $RequiredAccessMajorVersion) {
            throw ('Wrong Microsoft Access version: expected major ' +
                $RequiredAccessMajorVersion + ', COM returned ' + $accessVersion +
                ' (ProgID ' + $AccessProgId + '). No database was opened.')
        }
    }
    # Fail closed if the Access version cannot disable automation macros.
    # This is a metadata exporter, not a request to run database startup code.
    try {
        $access.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        if ([int]$access.AutomationSecurity -ne 3) {
            throw 'AutomationSecurity did not remain ForceDisable.'
        }
    } catch {
        throw ('Cannot confirm that VBA macros are disabled for Access automation: ' + $_.Exception.Message)
    }
    $access.OpenCurrentDatabase($workingCopy, $false)
    $database = $access.CurrentDb()

    if (-not $MacrosOnly) {
    if (-not $ReportMetadataOnly) {
        foreach ($form in $access.CurrentProject.AllForms) {
            Export-SaveAsText 'form' 2 ([string]$form.Name)
        }
    }
    $availableReports = @(foreach ($report in $access.CurrentProject.AllReports) { [string]$report.Name })
    if ($PSBoundParameters.ContainsKey('ReportNames')) {
        foreach ($requested in $ReportNames) {
            if (@($availableReports | Where-Object { $_ -ceq $requested }).Count -ne 1) { throw 'Selected report name is missing or ambiguous.' }
        }
        $availableReports = @($ReportNames)
    }
    foreach ($reportName in $availableReports) {
        Export-SaveAsText 'report' 3 $reportName
        if ($IncludeReportMetadata) {
            $reportSource = $script:entries[$script:entries.Count - 1]
            if ($reportSource.status -eq 'source_only') {
                Export-ReportMetadata $reportName $reportSource.sha256
            } else {
                Add-Entry 'report_metadata' $reportName 'failed' 'access-report-design-metadata' '' 'Matching report source export failed.'
            }
        }
    }
    if (-not $ReportMetadataOnly) {
    foreach ($module in $access.CurrentProject.AllModules) {
        Export-SaveAsText 'module' 5 ([string]$module.Name)
    }
    foreach ($query in $database.QueryDefs) {
        Export-Query ([string]$query.Name) ([string]$query.SQL)
    }

    }
    }
    if (-not $ReportMetadataOnly) {
    foreach ($macro in $access.CurrentProject.AllMacros) {
        Export-SaveAsText 'macro' 4 ([string]$macro.Name)
    }
    if ($IncludeQueryMetadata) {
        try { Export-QueryMetadata }
        catch {
            Add-Entry 'query_metadata' '(DAO query fields)' 'failed' 'access-dao-field-metadata' '' ('HRESULT ' + [string]$_.Exception.HResult)
        }
    }

    }
    if (-not $MacrosOnly -and -not $ReportMetadataOnly) {
    # VBProject access may be disabled by Office Trust Center. Explicitly record
    # that failure; never change security settings automatically.
    try {
        $vbProject = $access.VBE.ActiveVBProject
        foreach ($component in $vbProject.VBComponents) {
            $componentName = [string]$component.Name
            $extension = if ([int]$component.Type -eq 1) { '.bas' } else { '.cls' }
            $target = New-ArtifactPath 'vba' $extension
            try {
                $component.Export($target.absolute)
                Add-Entry 'vba' $componentName 'source_only' 'vbide-export' $target.relative ''
            } catch {
                $originalError = $_.Exception.Message
                # VBIDE.Export is unreliable for some document/class modules.
                # A code-only fallback still obtains actual source lines, but
                # class designer attributes and binary properties are missing.
                try {
                    $count = [int]$component.CodeModule.CountOfLines
                    if ($count -le 0) {
                        throw 'The component exposes no VBA source lines.'
                    }
                    $code = [string]$component.CodeModule.Lines(1, $count)
                    $header = 'Attribute VB_Name = "{0}"' -f $componentName.Replace('"', '""')
                    [IO.File]::WriteAllText($target.absolute,
                        ($header + [Environment]::NewLine + $code),
                        (New-Object System.Text.UTF8Encoding($false)))
                    Add-Entry 'vba' $componentName 'source_only' 'vbide-codemodule-utf8' $target.relative (
                        'VBIDE.Export failed; imported CodeModule source only: ' + $originalError)
                } catch {
                    Add-Entry 'vba' $componentName 'failed' 'vbide-export' '' (
                        $originalError + '; CodeModule fallback: ' + $_.Exception.Message)
                }
            }
        }
    } catch {
        Add-Entry 'vba' '(VBProject)' 'unavailable' 'vbide-export' '' (
            'VBA project access unavailable (Office Trust Center, project lock, or COM error): ' + $_.Exception.Message)
    }
    }
} finally {
    if ($null -ne $database) {
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($database) } catch {}
        $database = $null
    }
    if ($null -ne $access) {
        try { $access.CloseCurrentDatabase() } catch {}
        try { $access.Quit() } catch {}
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($access) } catch {}
        $access = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($null -ne $scratch -and (Test-Path -LiteralPath $scratch)) {
        # Only delete our fresh temporary copy, never the original or export.
        Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue
    }
}

$afterHash = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
if ($afterHash -ne $originalHash) {
    throw 'Source file hash changed unexpectedly. Investigate before continuing.'
}

$manifest = [ordered]@{
    format = 'linaccess-bridge-v1'
    exported_utc = [DateTime]::UtcNow.ToString('o')
    access = [ordered]@{
        prog_id = $AccessProgId
        version = $accessVersion
    }
    source = [ordered]@{
        filename = [IO.Path]::GetFileName($source)
        sha256 = $originalHash.ToLowerInvariant()
    }
    objects = @($script:entries.ToArray())
}
if ($MacrosOnly) { $manifest['scope'] = 'macros_only' }
if ($ReportMetadataOnly) { $manifest['scope'] = 'report_metadata_only' }
$json = ConvertTo-Json -InputObject $manifest -Depth 8
[IO.File]::WriteAllText((Join-Path $destination 'manifest.json'),
    $json, (New-Object System.Text.UTF8Encoding($false)))
Write-Host ('LinAccess bridge export completed: ' + $destination)
Write-Host ('Microsoft Access version: ' + $accessVersion + ' via ' + $AccessProgId)
Write-Host ('Objects recorded: ' + $script:entries.Count)
Write-Host 'Failures and unavailable objects are explicitly listed in manifest.json.'
