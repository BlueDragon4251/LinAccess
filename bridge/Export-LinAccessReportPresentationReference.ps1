#Requires -Version 5.1
<#
One formatted-text reference of the original Kassenbericht on the pinned
synthetic Access 11 handoff. This reads the report's test-data results.
No physical printing, original database modifications or automatic upload.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$HandoffZip,
    [string]$OutputDirectory,
    [switch]$SelfTest
)
Set-StrictMode -Version Latest
$ErrorActionPreference='Stop'
$archiveHash='99391a8e43df3016982f714e56345a9e736fb7bde41a5709df3181a4abbec7ac'
$databaseHash='d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102'
$reportHash='7b8e0e30b8dbd96f10072991d36e7dec793ddd14832a271a2d1e4f1046e455aa'
$reportName='Kassenbericht'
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
        $dbEntry=Get-ExactEntry $zip 'database-002/Kassa_CSE_V2.0.mdb'
        if($dbEntry.Length -ne 31227904){throw 'Pinned MDB size mismatch.'}
        $source=Join-Path $work 'reference.mdb'
        [IO.Compression.ZipFileExtensions]::ExtractToFile($dbEntry,$source,$false)
        if((HashFile $source) -ne $databaseHash){throw 'Pinned MDB fingerprint mismatch.'}
    }finally{$zip.Dispose()}
    Write-Host 'Exact Kassenbericht source and MDB verified.'
    if($SelfTest){Write-Host 'Presentation-reference preflight passed without Access COM.';return}
    $access=New-Object -ComObject Access.Application.11
    if([string]$access.Version -notmatch '^11([.,]|$)'){throw 'Access 11.0 required.'}
    $access.AutomationSecurity=3
    if([int]$access.AutomationSecurity -ne 3){throw 'Cannot confirm disabled automation macros.'}
    $access.OpenCurrentDatabase($source,$false);$opened=$true
    $saved=Join-Path $work 'source.txt'
    $access.SaveAsText(3,$reportName,$saved)
    if((HashFile $saved) -ne $reportHash){throw 'Exact source export mismatch.'}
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
    $output=Join-Path $OutputDirectory ('Kassenbericht-Access11-'+[DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ')+'-'+[guid]::NewGuid().ToString('N').Substring(0,8)+'.rtf')
    [IO.File]::Copy($rtf,$output,$false)
    Write-Host ('RTF: '+$output)
    Write-Host ('SHA256: '+(HashFile $output))
    Write-Host 'Only this report rendering from the synthetic copy; no physical print or automatic upload.'
}finally{
    if($null -ne $access){
        if($opened){try{$access.CloseCurrentDatabase()}catch{}}
        try{$access.Quit(2)}catch{}
        if([Runtime.InteropServices.Marshal]::IsComObject($access)){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($access)}
    }
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
