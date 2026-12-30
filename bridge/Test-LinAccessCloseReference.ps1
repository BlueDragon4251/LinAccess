#Requires -Version 5.1
<#
Access 11 reference for closing a bound, dirty, previously persisted row
after DAO deletes that row. Uses two independent copies of the exact reviewed
Kassa test MDB. No original application code, printing or shutdown action is
requested. Only synthetic counts, booleans and HRESULTs are emitted.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$HandoffZip,
    [switch]$ValidateOnly
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$archiveHash = '99391a8e43df3016982f714e56345a9e736fb7bde41a5709df3181a4abbec7ac'
$sourceHash = 'd9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102'
$sourceEntry = 'database-002/Kassa_CSE_V2.0.mdb'
$formName = 'M'+[char]0x00fc+'nzliste'
$tableName = 'tbl'+$formName
$keyName = 'M'+[char]0x00fc+'LiID'
if (!$ValidateOnly -and ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT -or [IntPtr]::Size -ne 4)) {
    throw 'Use 32-bit Windows PowerShell with Access 2003.'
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
    $rs = $Db.OpenRecordset(('SELECT [1 Cent] FROM ['+$tableName+'] WHERE ['+$keyName+']='+$Id),4)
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
function Run-Scenario([string]$Path,[bool]$DeleteRow) {
    if ((HashFile $Path) -ne $sourceHash) {throw 'Scenario copy mismatch.'}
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
        $stage='open_copy'
        $app.OpenCurrentDatabase($Path,$false)
        $opened=$true
        $db=$app.CurrentDb()
        if ([IO.Path]::GetFullPath([string]$db.Name) -ine [IO.Path]::GetFullPath($Path)) {throw 'Unexpected active database.'}
        foreach ($t in $db.TableDefs) {
            if (([long]$t.Attributes -band 1610612736) -ne 0) {throw 'Linked tables are not permitted in this probe.'}
        }
        $stage='seed'
        $row=$db.OpenRecordset(('SELECT ['+$keyName+'],[1 Cent] FROM ['+$tableName+']'),2)
        try {
            if (!$row.EOF) {throw 'Expected empty original coin table.'}
            $row.AddNew()
            $row.Fields.Item('1 Cent').Value=2.0
            $row.Update()
            $row.Bookmark=$row.LastModified
            $id=[long]$row.Fields.Item($keyName).Value
        } finally {$row.Close();$row=$null}
        $before=Get-PhysicalRow $db $id
        if ($before.count -ne 1 -or $before.coin -ne 2) {throw 'Persisted baseline failed.'}
        $stage='open_form'
        $cmd=$app.DoCmd
        # The real saved form is opened in Normal view with automation macros
        # disabled. No original handler is invoked by this script.
        $cmd.OpenForm($formName,0)
        $form=$app.Forms.Item($formName)
        if ([string]$form.RecordSource -ine $tableName -or [long]$form.Recordset.Fields.Item($keyName).Value -ne $id) {throw 'Unexpected bound record.'}
        $control=$form.Controls.Item('1 Cent')
        if ([string]$control.ControlSource -ne '1 Cent' -or [double]$control.Value -ne 2 -or [bool]$form.Dirty) {throw 'Baseline control mismatch.'}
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
        # Specify the same object explicitly; the original handler uses Close
        # on its active form, with the default object-save argument.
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
                } catch {Write-Warning 'Probe cleanup could not close the copied form.'}
                try {$app.CloseCurrentDatabase()} catch {Write-Warning 'Probe cleanup could not close the copied database.'}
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
$source=Join-Path $work 'source.mdb'
try {
    $zip=[IO.Compression.ZipFile]::OpenRead($archivePath)
    try {
        $entry=Get-ExactEntry $zip $sourceEntry
        if ($entry.Length -ne 31227904) {throw 'Unexpected MDB size.'}
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry,$source,$false)
    } finally {$zip.Dispose()}
    if ((HashFile $source) -ne $sourceHash) {throw 'Original MDB fingerprint mismatch.'}
    if ($ValidateOnly) {
        [ordered]@{status='verified_inputs_only';handoff_sha256=$archiveHash;source_sha256=$sourceHash} | ConvertTo-Json
        return
    }
    $positive=Join-Path $work 'positive.mdb'
    $deleted=Join-Path $work 'deleted.mdb'
    Copy-Item -LiteralPath $source -Destination $positive
    Copy-Item -LiteralPath $source -Destination $deleted
    $baseline=Run-Scenario $positive $false
    $experiment=$null
    if ($baseline.status -eq 'observed' -and $baseline.close_status -eq 'returned' -and !$baseline.form_loaded_after -and $baseline.row_count_after -eq 1 -and $baseline.synthetic_coin_after -eq 7) {
        # Allow Jet/COM to release the first isolated instance naturally.
        for ($i=0; $i -lt 20 -and @(Get-Process -Name MSACCESS -ErrorAction SilentlyContinue).Count -gt 0; $i++) { Start-Sleep -Milliseconds 250 }
        $experiment=Run-Scenario $deleted $true
    }
    if ((HashFile $source) -ne $sourceHash -or (HashFile $archivePath) -ne $archiveHash) {throw 'Original input changed.'}
    [ordered]@{
        format='linaccess-access11-dirty-close-reference-v1'
        handoff_sha256=$archiveHash;source_sha256=$sourceHash
        process_bits=[IntPtr]::Size*8
        baseline=$baseline; deleted=$experiment
    } | ConvertTo-Json -Depth 6
} finally {
    # Never recursively remove arbitrary directories or the input archive.
    foreach($name in @('source.mdb','positive.mdb','deleted.mdb','positive.ldb','deleted.ldb')) {
        $file=Join-Path $work $name
        if ([IO.File]::Exists($file)) {try {[IO.File]::Delete($file)} catch {Write-Warning 'Probe copy is still locked.'}}
    }
    try {[IO.Directory]::Delete($work,$false)} catch {Write-Warning 'Probe temporary directory could not be removed.'}
}
