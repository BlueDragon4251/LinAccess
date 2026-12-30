#Requires -Version 5.1
<#
Access 11 reference for closing a bound, dirty, previously persisted row
after DAO deletes that row. Uses two newly created empty Jet 4 databases.
Only an exact module-free single-textbox form design is extracted from the
reviewed handoff. No original MDB or VBA is opened, imported or executed.
Only synthetic counts, booleans and HRESULTs are emitted.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$HandoffZip,
    [switch]$ValidateOnly
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$archiveHash = '99391a8e43df3016982f714e56345a9e736fb7bde41a5709df3181a4abbec7ac'
$templateHash = '0cb3a5de38c0ec3ca8ced9846b87fa841ec45bf82f54243900604dc0506c9812'
$templateEntry = 'database-002/bridge/objects/000001_form.txt'
$formName = 'CloseProbe'
$tableName = 'qryt'+'blM'+[char]0x00fc+'nzliste'
$keyName = 'ID'
$controlName = 'KaEB'
# Actual Access 11 reference machine: the two-argument NewCurrentDatabase
# call terminated the PowerShell process with AccessViolationException.
# Keep the verified input-only path available; do not invite another crash.
if (!$ValidateOnly) {
    throw 'Reference run suspended: Access 11 COM crashed in NewCurrentDatabase. Use -ValidateOnly only.'
}
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function HashFile([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() }
function Get-ExactEntry($Archive,[string]$Name) {
    $entries = @($Archive.Entries | Where-Object {$_.FullName.Replace('\','/') -ceq $Name})
    if ($entries.Count -ne 1) {throw 'Handoff member missing or ambiguous.'}
    return $entries[0]
}
function Get-PhysicalRow($Db,[long]$Id) {
    $rs = $Db.OpenRecordset(('SELECT ['+$controlName+'] FROM ['+$tableName+'] WHERE ['+$keyName+']='+$Id),4)
    try {
        if ($rs.EOF) { return [ordered]@{count=0; coin=$null} }
        $value = $rs.Fields.Item(0).Value
        $rs.MoveNext()
        if (!$rs.EOF) {throw 'Nonunique probe record.'}
        return [ordered]@{count=1;coin=[double]$value}
    } finally { $rs.Close() }
}
function Read-HResult($ErrorRecord) {
    $errorObject = $ErrorRecord.Exception
    while ($null -ne $errorObject.InnerException) {$errorObject=$errorObject.InnerException}
    return ('0x{0:X8}' -f $errorObject.HResult)
}
function Run-Scenario([string]$Path,[string]$TemplatePath,[bool]$DeleteRow) {
    if ([IO.File]::Exists($Path) -or (HashFile $TemplatePath) -ne $templateHash) {throw 'Unsafe scenario input.'}
    if (@(Get-Process -Name MSACCESS -ErrorAction SilentlyContinue).Count -ne 0) {
        throw 'Close your existing Access windows first. No other Access process will be touched.'
    }
    $app=$db=$cmd=$form=$control=$row=$remaining=$t=$null
    $opened=$false
    $stage='create'
    try {
        $app=New-Object -ComObject 'Access.Application.11'
        $version=[string]$app.Version
        if ($version -notmatch '^11([.,]|$)') {throw 'Actual Access 11 required.'}
        $stage='macro_security'
        $app.AutomationSecurity=3
        if ([int]$app.AutomationSecurity -ne 3) {throw 'Could not disable automation macros.'}
        $stage='new_database'
        # Access 2002-2003 format (Jet 4). This creates an empty new MDB.
        $app.NewCurrentDatabase($Path,10)
        $opened=$true
        $db=$app.CurrentDb()
        if ([IO.Path]::GetFullPath([string]$db.Name) -ine [IO.Path]::GetFullPath($Path) -or [string]$db.Version -notmatch '^4([.,]|$)') {throw 'Unexpected active database or Jet version.'}
        if ([int]$app.CurrentProject.AllMacros.Count -ne 0 -or [int]$app.CurrentProject.AllModules.Count -ne 0 -or [int]$app.CurrentProject.AllForms.Count -ne 0) {throw 'Fresh empty database required.'}
        $db.Execute(('CREATE TABLE ['+$tableName+'] (['+$keyName+'] COUNTER CONSTRAINT [ProbePK] PRIMARY KEY, ['+$controlName+'] DOUBLE)'),128)
        $stage='seed'
        $row=$db.OpenRecordset(('SELECT ['+$keyName+'],['+$controlName+'] FROM ['+$tableName+']'),2)
        try {
            if (!$row.EOF) {throw 'Expected empty synthetic coin table.'}
            $row.AddNew()
            $row.Fields.Item($controlName).Value=2.0
            $row.Update()
            $row.Bookmark=$row.LastModified
            $id=[long]$row.Fields.Item($keyName).Value
        } finally {$row.Close();$row=$null}
        $before=Get-PhysicalRow $db $id
        if ($before.count -ne 1 -or $before.coin -ne 2) {throw 'Persisted baseline failed.'}
        $stage='load_eventless_design'
        # This exact SaveAsText form contains only one bound TextBox and its
        # label. Its original source name corresponds to our synthetic table.
        # Avoid CreateControl, which failed on this Access 11 installation.
        $app.LoadFromText(2,$formName,$TemplatePath)
        $cmd=$app.DoCmd
        $cmd.OpenForm($formName,1)
        $form=$app.Forms.Item($formName)
        if ([bool]$form.HasModule -or [int]$app.CurrentProject.AllMacros.Count -ne 0 -or [int]$app.CurrentProject.AllModules.Count -ne 0) {throw 'Unexpected executable code in probe design.'}
        $form.RecordSource=$tableName
        $control=$form.Controls.Item($controlName)
        if ([string]$control.ControlSource -ne $controlName) {throw 'Unexpected bound control design.'}
        $cmd.Close(2,$formName,1)
        $control=$form=$null
        $stage='open_form'
        $cmd.OpenForm($formName,0)
        $form=$app.Forms.Item($formName)
        if ([string]$form.RecordSource -ine $tableName -or [long]$form.Recordset.Fields.Item($keyName).Value -ne $id) {throw 'Unexpected bound record.'}
        $control=$form.Controls.Item($controlName)
        if ([string]$control.ControlSource -ne $controlName -or [double]$control.Value -ne 2 -or [bool]$form.Dirty) {throw 'Baseline control mismatch.'}
        $stage='dirty'
        $control.Value=7.0
        if (![bool]$form.Dirty -or [double]$control.Value -ne 7) {throw 'The persisted row did not become dirty.'}
        $dirtyPhysical=Get-PhysicalRow $db $id
        if ($dirtyPhysical.count -ne 1 -or $dirtyPhysical.coin -ne 2) {throw 'Dirty value was not buffered.'}
        $stage='delete'
        if ($DeleteRow) {
            $db.Execute(('DELETE FROM ['+$tableName+'] WHERE ['+$keyName+']='+$id),128)
            if ([int]$db.RecordsAffected -ne 1) {throw 'DAO did not delete exactly the probe row.'}
            if ((Get-PhysicalRow $db $id).count -ne 0) {throw 'Probe row still exists after deletion.'}
        }
        $stage='close'
        $closeStatus='returned'
        $closeHresult=$null
        # Match the original operation's default object-save argument, but
        # in a purely synthetic form with no original business handlers.
        try {$cmd.Close(2,$formName)} catch {$closeStatus='error';$closeHresult=Read-HResult $_}
        $stage='observe'
        $loaded=[bool]$app.CurrentProject.AllForms.Item($formName).IsLoaded
        $dirty=$null
        $dirtyError=$null
        if ($loaded) {
            try {$dirty=[bool]$app.Forms.Item($formName).Dirty} catch {$dirtyError=Read-HResult $_}
        }
        $after=Get-PhysicalRow $db $id
        return [ordered]@{
            status='observed';access_version=$version;delete_row=$DeleteRow
            persisted_before=$true;dirty_before=$true;buffered_before=$true
            close_status=$closeStatus;close_hresult=$closeHresult;form_loaded_after=$loaded
            dirty_after=$dirty;dirty_after_hresult=$dirtyError
            row_count_after=$after.count;synthetic_coin_after=$after.coin
        }
    } catch {
        # The exception text may contain local paths; emit only the operation
        # and HRESULT, not messages or database content.
        return [ordered]@{status='unavailable';stage=$stage;hresult=(Read-HResult $_);delete_row=$DeleteRow}
    } finally {
        if ($null -ne $app) {
            if ($opened) {
                try {
                    if ($app.CurrentProject.AllForms.Item($formName).IsLoaded) {
                        $remaining=$app.Forms.Item($formName)
                        if ($remaining.Dirty) {$remaining.Undo()}
                        $app.DoCmd.Close(2,$formName,2)
                    }
                } catch {Write-Warning 'Probe cleanup could not close the synthetic form.'}
                try {$app.CloseCurrentDatabase()} catch {Write-Warning 'Probe cleanup could not close the synthetic database.'}
            }
            try {$app.Quit(2)} catch {Write-Warning 'Probe cleanup could not quit its Access instance.'}
        }
        $row=$control=$form=$cmd=$db=$app=$remaining=$t=$null
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
$archivePath=(Resolve-Path -LiteralPath $HandoffZip).ProviderPath
if ((HashFile $archivePath) -ne $archiveHash) {throw 'Exact known test-handoff ZIP required.'}
$work=Join-Path ([IO.Path]::GetTempPath()) ('linaccess-close-reference-'+[guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Path $work
$template=Join-Path $work 'probe-form.txt'
try {
    $zip=[IO.Compression.ZipFile]::OpenRead($archivePath)
    try {
        $entry=Get-ExactEntry $zip $templateEntry
        if ($entry.Length -ne 5287) {throw 'Unexpected form design size.'}
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry,$template,$false)
    } finally {$zip.Dispose()}
    if ((HashFile $template) -ne $templateHash) {throw 'Form design fingerprint mismatch.'}
    $designText=[Text.Encoding]::ASCII.GetString([IO.File]::ReadAllBytes($template))
    if ($designText -match '(?im)^\s*(?:(?:On[A-Za-z]+|Before[A-Za-z]+|After[A-Za-z]+|HasModule)\s*=|CodeBehindForm\b|CodeBehindReport\b|Begin\s+EmbeddedMacro\b)' -or $designText -match '(?i)\[Event Procedure\]') {throw 'Template has executable definitions.'}
    if ($ValidateOnly) {
        [ordered]@{status='verified_inputs_only';handoff_sha256=$archiveHash;template_sha256=$templateHash} | ConvertTo-Json
        return
    }
    $positive=Join-Path $work 'positive.mdb'
    $deleted=Join-Path $work 'deleted.mdb'
    $baseline=Run-Scenario $positive $template $false
    $experiment=$null
    if ($baseline.status -eq 'observed' -and $baseline.close_status -eq 'returned' -and !$baseline.form_loaded_after -and $baseline.row_count_after -eq 1 -and $baseline.synthetic_coin_after -eq 7) {
        # Allow Jet/COM to release the first isolated instance naturally.
        for ($i=0; $i -lt 20 -and @(Get-Process -Name MSACCESS -ErrorAction SilentlyContinue).Count -gt 0; $i++) { Start-Sleep -Milliseconds 250 }
        $experiment=Run-Scenario $deleted $template $true
    }
    if ((HashFile $template) -ne $templateHash -or (HashFile $archivePath) -ne $archiveHash) {throw 'Original input changed.'}
    [ordered]@{
        format='linaccess-access11-dirty-close-reference-v2'
        handoff_sha256=$archiveHash;template_sha256=$templateHash
        process_bits=[IntPtr]::Size*8
        baseline=$baseline; deleted=$experiment
    } | ConvertTo-Json -Depth 6
} finally {
    # Never recursively remove arbitrary directories or the input archive.
    foreach($name in @('probe-form.txt','positive.mdb','deleted.mdb','positive.ldb','deleted.ldb')) {
        $file=Join-Path $work $name
        if ([IO.File]::Exists($file)) {try {[IO.File]::Delete($file)} catch {Write-Warning 'Probe file is still locked.'}}
    }
    try {[IO.Directory]::Delete($work,$false)} catch {Write-Warning 'Probe temporary directory could not be removed.'}
}
