#Requires -Version 5.1
<#
Retry unread report group metadata using only an existing verified test handoff.
No database or non-report inventory is returned; the output is a small local ZIP.
Use 32-bit Windows PowerShell with Access 11.0. No automatic upload.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$HandoffZip,
    [Parameter(Mandatory=$true)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$ExpectedArchiveHash,
    [ValidatePattern('^database-[0-9]{3}$')][string]$DatabaseDirectory = 'database-002',
    [string]$OutputDirectory = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'LinAccess-ReportRetry')
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT -or [IntPtr]::Size -ne 4) {
    throw 'Run this script in 32-bit Windows PowerShell with Access 2003 installed.'
}
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function HashFile([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() }
function Get-ArchiveEntry($Archive, [string]$Name) {
    $entries = @($Archive.Entries | Where-Object { $_.FullName.Replace('\','/') -ceq $Name })
    if ($entries.Count -ne 1) { throw ('Missing or ambiguous entry: '+$Name) }
    return $entries[0]
}
function Read-ArchiveJson($Archive, [string]$Name) {
    $entry = Get-ArchiveEntry $Archive $Name
    if ($entry.Length -gt 2097152) { throw 'JSON entry exceeds bound.' }
    $stream = $entry.Open()
    try { $reader = New-Object IO.StreamReader($stream); try { return (ConvertFrom-Json -InputObject $reader.ReadToEnd()) } finally { $reader.Dispose() } }
    finally { $stream.Dispose() }
}
function SafeObjectFile([string]$Relative) {
    if ($Relative -cnotmatch '^objects/[0-9]{6}_(report|report_metadata)\.(txt|json)$') { throw 'Unexpected report artifact path.' }
    return $Relative
}
$archivePath = (Resolve-Path -LiteralPath $HandoffZip).ProviderPath
if ((HashFile $archivePath) -ne $ExpectedArchiveHash.ToLowerInvariant()) { throw 'Handoff ZIP fingerprint mismatch.' }
$bridgeScript = Join-Path $PSScriptRoot 'Export-LinAccessBridge.ps1'
if (!(Test-Path -LiteralPath $bridgeScript -PathType Leaf)) { throw 'Keep the matching Export-LinAccessBridge.ps1 next to this script.' }
$work = Join-Path ([IO.Path]::GetTempPath()) ('linaccess-report-retry-'+[guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $work
try {
    $zip = [IO.Compression.ZipFile]::OpenRead($archivePath)
    try {
        $prefix = $DatabaseDirectory+'/bridge/'
        $old = Read-ArchiveJson $zip ($prefix+'manifest.json')
        if ($old.format -ne 'linaccess-bridge-v1' -or $old.access.version -notmatch '^11([.,]|$)' -or $old.source.sha256 -notmatch '^[a-fA-F0-9]{64}$') { throw 'Original Access 2003 bridge manifest required.' }
        $name = [string]$old.source.filename
        if ($name -notmatch '^[^/\\:]+\.mdb$' -or $name -in @('.','..')) { throw 'Unexpected MDB name.' }
        $source = Join-Path $work $name
        $entry = Get-ArchiveEntry $zip ($DatabaseDirectory+'/'+$name)
        if ($entry.Length -le 0 -or $entry.Length -gt 2147483648) { throw 'Invalid MDB size.' }
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry,$source,$false)
        if ((HashFile $source) -ne $old.source.sha256.ToLowerInvariant()) { throw 'Original MDB fingerprint mismatch.' }
        $wanted = @{}
        foreach ($receipt in $old.objects) {
            if ($receipt.kind -ne 'report_metadata' -or $receipt.status -ne 'metadata_only') { continue }
            $metadataPath = $prefix+(SafeObjectFile $receipt.file)
            $data = Read-ArchiveJson $zip $metadataPath
            if ($data.format -ne 'linaccess-access-report-groups-v1' -or $data.source_sha256 -ne $old.source.sha256 -or $data.report_name -cne $receipt.name -or $data.levels.Count -ne 10) { throw 'Original report metadata mismatch.' }
            # Target only reports with no successful group reads. Reports that
            # were already inspected need no repeat or diagnostic-only update.
            if (@($data.levels | Where-Object {$_.status -eq 'read'}).Count -gt 0) { continue }
            $reports = @($old.objects | Where-Object {$_.kind -eq 'report' -and $_.name -ceq $receipt.name -and $_.status -eq 'source_only'})
            if ($reports.Count -ne 1 -or $reports[0].sha256 -ne $data.report_sha256 -or $wanted.ContainsKey($receipt.name)) { throw 'Original report source mismatch.' }
            $wanted[$receipt.name] = [string]$reports[0].sha256
        }
        if ($wanted.Count -eq 0) { throw 'No reports with wholly unavailable group metadata found.' }
    } finally { $zip.Dispose() }
    $export = Join-Path $work 'bridge'
    & $bridgeScript -DatabasePath $source -OutputDirectory $export -AccessProgId Access.Application.11 -RequiredAccessMajorVersion 11 -ReportMetadataOnly -ReportNames @($wanted.Keys)
    $manifestPath = Join-Path $export 'manifest.json'
    $result = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($result.scope -ne 'report_metadata_only' -or $result.source.sha256 -ne $old.source.sha256 -or $result.access.version -notmatch '^11([.,]|$)') { throw 'Retry result identity mismatch.' }
    $diagnostics = foreach ($reportName in $wanted.Keys) {
        $reportEntries = @($result.objects | Where-Object {$_.name -ceq $reportName -and $_.kind -eq 'report'})
        $metadataEntries = @($result.objects | Where-Object {$_.name -ceq $reportName -and $_.kind -eq 'report_metadata'})
        if ($reportEntries.Count -ne 1 -or $metadataEntries.Count -ne 1) { throw 'Missing retry report pair.' }
        $report = $reportEntries[0]; $metadata = $metadataEntries[0]
        if ($report.status -ne 'source_only' -or $report.sha256 -ne $wanted[$reportName]) {
            # Never include unmatched report bytes in a supplement. Keep only
            # structured failed entries; not an importable success.
            foreach($item in @($report,$metadata)) {
                if ($item.file) { Remove-Item -LiteralPath (Join-Path $export (SafeObjectFile $item.file)) -Force }
                $item.status='failed'; $item.file=''; $item.sha256=''; $item.detail='Exact original report bytes did not match.'
            }
            [pscustomobject]@{name=$reportName;status='source_mismatch';read_levels=0}
            continue
        }
        $read = 0
        if ($metadata.status -eq 'metadata_only') {
            $data = Get-Content -LiteralPath (Join-Path $export (SafeObjectFile $metadata.file)) -Raw -Encoding UTF8 | ConvertFrom-Json
            $read = @($data.levels | Where-Object {$_.status -eq 'read'}).Count
        }
        [pscustomobject]@{name=$reportName;status=$metadata.status;read_levels=$read}
    }
    [IO.File]::WriteAllText($manifestPath,(ConvertTo-Json -InputObject $result -Depth 10),(New-Object Text.UTF8Encoding($false)))
    # The exporter writes only report source and metadata here; reject anything
    # unexpected. Validate each artifact after the source comparison.
    $allowed = @('manifest.json')
    foreach ($item in $result.objects) {
        if ($item.kind -notin @('report','report_metadata') -or !$wanted.ContainsKey($item.name)) { throw 'Unexpected retry object.' }
        if ($item.file) {
            $relative = SafeObjectFile $item.file
            if ((HashFile (Join-Path $export $relative)) -ne $item.sha256) { throw 'Retry artifact hash mismatch.' }
            $allowed += $relative
        }
    }
    $actual = @(Get-ChildItem -LiteralPath $export -File -Recurse | ForEach-Object {$_.FullName.Substring($export.Length+1).Replace('\','/')})
    if ($actual.Count -ne $allowed.Count -or @($actual | Where-Object {$_ -cnotin $allowed}).Count -gt 0) { throw 'Unexpected files in retry export.' }
    if (!(Test-Path -LiteralPath $OutputDirectory)) { $null=New-Item -ItemType Directory -Path $OutputDirectory -Force }
    $output = Join-Path $OutputDirectory ('ReportRetry-'+[DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ')+'-'+[guid]::NewGuid().ToString('N').Substring(0,8)+'.zip')
    try {
        [IO.Compression.ZipFile]::CreateFromDirectory($export,$output)
        $packed = [IO.Compression.ZipFile]::OpenRead($output)
        try {
            $files = @($packed.Entries | Where-Object {!$_.FullName.Replace('\','/').EndsWith('/')})
            if ($files.Count -ne $actual.Count) { throw 'Retry ZIP file count mismatch.' }
            foreach ($relative in $actual) {
                $entry = Get-ArchiveEntry $packed $relative
                $stream = $entry.Open(); $sha = [Security.Cryptography.SHA256]::Create()
                try { $digest = [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','').ToLowerInvariant() }
                finally { $sha.Dispose(); $stream.Dispose() }
                if ($digest -ne (HashFile (Join-Path $export $relative))) { throw 'Retry ZIP entry hash mismatch.' }
            }
        } finally { $packed.Dispose() }
        if ((HashFile $archivePath) -ne $ExpectedArchiveHash.ToLowerInvariant()) { throw 'Original handoff ZIP changed unexpectedly.' }
    } catch {
        if (Test-Path -LiteralPath $output) { Remove-Item -LiteralPath $output -Force }
        throw
    }
    $diagnostics | Format-Table -AutoSize
    Write-Host ('ZIP: '+$output)
    Write-Host ('SHA256: '+(HashFile $output))
    Write-Host 'Only matching report sources and metadata; no MDB or other database contents. No automatic upload.'
} finally { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
