#Requires -Version 5.1
<#
One formatted-text reference of the original Kassenbericht on the pinned
synthetic Access 11 handoff. This reads the report's test-data results.
No physical printing, original database modifications or automatic upload.
SyntheticReference replaces only the named query in the verified temporary
copy with two fixed artificial rows. It is not an original-data rendering.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$HandoffZip,
    [string]$OutputDirectory,
    [switch]$SyntheticReference,
    [switch]$SelfTest
)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
$archiveHash='99391a8e43df3016982f714e56345a9e736fb7bde41a5709df3181a4abbec7ac'
$databaseHash='d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102'
$reportHash='7b8e0e30b8dbd96f10072991d36e7dec793ddd14832a271a2d1e4f1046e455aa'
$reportName='Kassenbericht'
$queryName='qryTagesberichtKassa'
$queryHash='f3faa4430a4f9ed79ce6359f4f68cfe5525317c81d76909033ec4cdf354d8958'
$probeName='LinAccessPresentationProbe'
$probeStatements=@(
    'CREATE TABLE [LinAccessPresentationProbe] ([Jahr] TEXT(4), [Monat] TEXT(2), [Tag] TEXT(2), [Datum nach Tagen] TEXT(80), [BuTyp] LONG, [Art] TEXT(32), [STGNr] LONG, [SteuerName] TEXT(32), [Summe] CURRENCY, [LottoEin] CURRENCY, [LottoAus] CURRENCY, [Geldfluss] LONG)',
    "INSERT INTO [LinAccessPresentationProbe] VALUES ('2017','01','02','Montag, 2. Januar 2017',1,'Probe',0,'Probe 0',6.67,12.34,-5.67,-1)",
    "INSERT INTO [LinAccessPresentationProbe] VALUES ('2017','01','02','Montag, 2. Januar 2017',1,'Probe',1,'Probe 1',8.00,0,0,-1)"
)
$probeSelect='SELECT [Jahr],[Monat],[Tag],[Datum nach Tagen],[BuTyp],[Art],[STGNr],[SteuerName],[Summe],[LottoEin],[LottoAus],[Geldfluss] FROM [LinAccessPresentationProbe] ORDER BY [Jahr] DESC,[Monat] DESC,[Tag] DESC,[BuTyp],[STGNr];'
function HashFile([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() }
function Get-ExactEntry($Archive,[string]$Name) {
    $entries=@($Archive.Entries | Where-Object {$_.FullName.Replace('\','/') -ceq $Name})
    if($entries.Count -ne 1){throw 'Missing or ambiguous pinned archive entry.'}
    return $entries[0]
}
function Get-EntryHash($Entry) {
    $stream=$Entry.Open();$sha=[Security.Cryptography.SHA256]::Create()
    try {return ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','').ToLowerInvariant()}
    finally {$sha.Dispose();$stream.Dispose()}
}
function TraceLiteralExpressions($Application) {
    # These are data-independent diagnostics, not report-control evidence.
    $expressions=[ordered]@{
        FormatDollar='Format$(#01/02/2017#,"yyyy")'
        Format='Format(#01/02/2017#,"yyyy")'
        IIf='IIf(0=0,"LINACCESS","")'
    }
    foreach($name in $expressions.Keys){
        try{
            $value=$Application.Eval($expressions[$name])
            $expected=if($name -eq 'IIf'){'LINACCESS'}else{'2017'}
            if([string]$value -ceq $expected){Write-Host ("Literal expression ${name}: expected result")}
            else{Write-Host ("Literal expression ${name}: unexpected result")}
        }catch{Write-Host ("Literal expression ${name}: unavailable ("+$_.Exception.HResult.ToString('X8')+')')}
    }
    try{
        $broken=0;$unavailable=0;$count=0
        foreach($reference in $Application.References){
            $count++
            try{if([bool]$reference.IsBroken){$broken++}}catch{$unavailable++}
        }
        Write-Host ("Reference diagnostics: $broken broken, $unavailable unreadable, $count inspected (no paths).")
    }catch{Write-Host 'Reference diagnostics unavailable.'}
}
if(!$SelfTest -and ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT -or [IntPtr]::Size -ne 4)){
    throw 'Run this in 32-bit Windows PowerShell with Access 2003.'
}
if(!$SelfTest -and (Get-Process -Name MSACCESS -ErrorAction SilentlyContinue)){
    throw 'Close your open Access windows before this isolated reference.'
}
$archivePath=(Resolve-Path -LiteralPath $HandoffZip).ProviderPath
if((HashFile $archivePath) -ne $archiveHash){throw 'Handoff ZIP fingerprint mismatch.'}
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$work=Join-Path ([IO.Path]::GetTempPath()) ('linaccess-presentation-'+[guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Path $work
$access=$null;$opened=$false
try {
    $zip=[IO.Compression.ZipFile]::OpenRead($archivePath)
    try{
        $manifestEntry=Get-ExactEntry $zip 'database-002/bridge/manifest.json'
        if($manifestEntry.Length -gt 2097152){throw 'Pinned manifest exceeds bound.'}
        $stream=$manifestEntry.Open();$reader=New-Object IO.StreamReader($stream,[Text.Encoding]::UTF8,$true)
        try{$manifest=$reader.ReadToEnd()|ConvertFrom-Json}finally{$reader.Dispose();$stream.Dispose()}
        if($manifest.format -ne 'linaccess-bridge-v1' -or $manifest.access.version -notmatch '^11([.,]|$)' -or $manifest.source.sha256 -ne $databaseHash){throw 'Pinned manifest identity mismatch.'}
        $reports=@($manifest.objects|Where-Object {$_.kind -eq 'report' -and $_.name -ceq $reportName -and $_.status -eq 'source_only'})
        if($reports.Count -ne 1 -or $reports[0].sha256 -ne $reportHash){throw 'Pinned report identity mismatch.'}
        $reportFile=([string]$reports[0].file).Replace('\','/')
        if($reportFile -cnotmatch '^objects/[0-9]+_report\.txt$'){throw 'Invalid pinned report path.'}
        $reportEntry=Get-ExactEntry $zip ('database-002/bridge/'+$reportFile)
        if($reportEntry.Length -gt 16777216 -or (Get-EntryHash $reportEntry) -ne $reportHash){throw 'Pinned source bytes mismatch.'}
        if($SyntheticReference){
            $queries=@($manifest.objects|Where-Object {$_.kind -eq 'query' -and $_.name -ceq $queryName -and $_.status -eq 'source_only'})
            if($queries.Count -ne 1 -or $queries[0].sha256 -ne $queryHash){throw 'Pinned query identity mismatch.'}
            $queryFile=([string]$queries[0].file).Replace('\','/')
            if($queryFile -cnotmatch '^objects/[0-9]+_query\.sql$'){throw 'Invalid pinned query path.'}
            $queryEntry=Get-ExactEntry $zip ('database-002/bridge/'+$queryFile)
            if($queryEntry.Length -gt 1048576 -or (Get-EntryHash $queryEntry) -ne $queryHash){throw 'Pinned query source bytes mismatch.'}
        }
        $dbEntry=Get-ExactEntry $zip 'database-002/Kassa_CSE_V2.0.mdb'
        if($dbEntry.Length -ne 31227904){throw 'Pinned MDB size mismatch.'}
        $source=Join-Path $work 'reference.mdb'
        [IO.Compression.ZipFileExtensions]::ExtractToFile($dbEntry,$source,$false)
        if((HashFile $source) -ne $databaseHash){throw 'Pinned MDB fingerprint mismatch.'}
    }finally{$zip.Dispose()}
    Write-Host 'Exact Kassenbericht source and MDB verified.'
    if($SelfTest){
        if($SyntheticReference){Write-Host 'Pinned query and synthetic reference preflight passed without Access COM.'}
        else{Write-Host 'Presentation-reference preflight passed without Access COM.'}
        return
    }
    $access=New-Object -ComObject Access.Application.11
    if([string]$access.Version -notmatch '^11([.,]|$)'){throw 'Access 11.0 required.'}
    $access.AutomationSecurity=3
    if([int]$access.AutomationSecurity -ne 3){throw 'Cannot confirm disabled automation macros.'}
    $access.OpenCurrentDatabase($source,$false);$opened=$true
    $saved=Join-Path $work 'source.txt'
    $access.SaveAsText(3,$reportName,$saved)
    if((HashFile $saved) -ne $reportHash){throw 'Exact source export mismatch.'}
    if($SyntheticReference){
        TraceLiteralExpressions $access
        # The original MDB and archive are untouched. Check every target
        # against the already verified copy before any writes to that copy.
        $db=$access.CurrentDb()
        $defs=@($db.QueryDefs|Where-Object {[string]$_.Name -ceq $queryName})
        if($defs.Count -ne 1){throw 'Pinned query not found in temporary copy.'}
        $q=$defs[0]
        if(@($db.TableDefs|Where-Object {[string]$_.Name -ieq $probeName}).Count -ne 0){throw 'Synthetic table name already exists.'}
        foreach($statement in $probeStatements){$db.Execute($statement,128)}
        $q.SQL=$probeSelect
        if((([string]$q.SQL).Trim() -replace '\s+',' ') -ne $probeSelect){throw 'Synthetic query readback mismatch.'}
        $rs=$db.OpenRecordset($queryName,4) # dbOpenSnapshot
        try{
            $rs.MoveLast()
            if([int]$rs.RecordCount -ne 2){throw 'Synthetic query must return exactly two rows.'}
        }finally{$rs.Close()}
        Remove-Item -LiteralPath $saved
        $access.SaveAsText(3,$reportName,$saved)
        if((HashFile $saved) -ne $reportHash){throw 'Report design changed during synthetic probe.'}
        Write-Host 'Exact report design, synthetic two-row query verified. Not an original-data result.'
    }
    $rtf=Join-Path $work 'reference.rtf'
    # acOutputReport=3, acFormatRTF. Export to file, never PrintOut.
    $access.DoCmd.OutputTo(3,$reportName,'Rich Text Format (*.rtf)',$rtf,$false)
    if(!(Test-Path -LiteralPath $rtf)){throw 'Access did not produce the reference.'}
    $item=Get-Item -LiteralPath $rtf
    if($item.Length -lt 6 -or $item.Length -gt 20971520){throw 'Unexpected RTF output size.'}
    $stream=[IO.File]::OpenRead($rtf);$header=New-Object byte[] 5
    try{if($stream.Read($header,0,5) -ne 5 -or [Text.Encoding]::ASCII.GetString($header) -cne '{\rtf'){throw 'Unexpected RTF header.'}}finally{$stream.Dispose()}
    $access.CloseCurrentDatabase();$opened=$false
    if((HashFile $archivePath) -ne $archiveHash){throw 'Original archive changed.'}
    if([string]::IsNullOrWhiteSpace($OutputDirectory)){$OutputDirectory=Join-Path ([Environment]::GetFolderPath('Desktop')) 'LinAccess-ReportPresentation'}
    if(!(Test-Path -LiteralPath $OutputDirectory)){$null=New-Item -ItemType Directory -Path $OutputDirectory}
    $prefix=if($SyntheticReference){'Kassenbericht-Access11-Synthetic-'}else{'Kassenbericht-Access11-'}
    $output=Join-Path $OutputDirectory ($prefix+[DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ')+'-'+[guid]::NewGuid().ToString('N').Substring(0,8)+'.rtf')
    [IO.File]::Copy($rtf,$output,$false)
    Write-Host ('RTF: '+$output)
    Write-Host ('SHA256: '+(HashFile $output))
    if($SyntheticReference){Write-Host 'Two fixed artificial rows, not original-data rendering. No print or automatic upload.'}
    else{Write-Host 'Only this report rendering from the synthetic copy; no physical print or automatic upload.'}
}finally{
    if($null -ne $access){
        if($opened){try{$access.CloseCurrentDatabase()}catch{}}
        try{$access.Quit(2)}catch{}
        if([Runtime.InteropServices.Marshal]::IsComObject($access)){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($access)}
    }
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
