#Requires -Version 5.1
<#
One-shot Access 2003 test-fixture handoff. Run in 32-bit Windows PowerShell
on the Access 11.0 computer. No live database is opened or modified.
Only select synthetic/test MDBs, including explicitly selected linked MDBs.
A public Git upload is optional (-NoUpload skips it) and requires confirmation.
#>
[CmdletBinding()]
param(
    [string[]]$DatabasePath,
    [string]$OutputDirectory = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'LinAccess-Handoff'),
    [string]$ResumeExport,
    [switch]$NoUpload,
    [switch]$SkipReference,
    [switch]$SelfTest
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repository = 'https://github.com/BlueDragon4251/LinAccess.git'
$branch = 'fixtures/access2003-handoff'
$toolRevision = '45e6086c00773f46bfe18acbab11b0980e6bf16b'
$toolHashes = [ordered]@{
    'Export-LinAccessBridge.ps1' = 'a99748be728b8fc182193e65d1fc7ca4cb3dcebc201581652e50ca292dec0740'
    'Test-LinAccessReference.ps1' = '60e89c037b690731f68fcb6ddc0dd5982ac913227c5d7590f7f66e4d490305c9'
}

function HashFile([string]$Path) {
    (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}
function WriteJson([string]$Path, $Value) {
    [IO.File]::WriteAllText($Path, (ConvertTo-Json -InputObject $Value -Depth 30), (New-Object Text.UTF8Encoding($false)))
}
function Get-Property($Object, [string]$Name) {
    try {
        $value = $Object.Properties.Item($Name).Value
        if ($null -eq $value -or $value -is [DBNull]) { return [ordered]@{status='null'} }
        if ([Runtime.InteropServices.Marshal]::IsComObject($value) -or $value -is [array]) {
            return [ordered]@{status='unsupported_type'}
        }
        return [ordered]@{status='read'; type=$value.GetType().FullName; value=[Convert]::ToString($value,[Globalization.CultureInfo]::InvariantCulture)}
    } catch { return [ordered]@{status='unavailable'; hresult=[int]$_.Exception.HResult} }
}
function Read-Properties($Object, [string[]]$Names) {
    $values = [ordered]@{}
    foreach ($name in $Names) { $values[$name] = Get-Property $Object $name }
    return $values
}
function Test-ConnectionSecret([string]$Connection) {
    return ($Connection -match '(?i)(?:^|;)\s*(?:PWD|PASSWORD|UID|USER\s*ID|TOKEN|API\s*KEY)\s*=')
}
function Get-AccessInventory([string]$Source, [string]$Destination) {
    $temp = Join-Path ([IO.Path]::GetTempPath()) ('linaccess-inventory-' + [guid]::NewGuid().ToString('N'))
    $null = New-Item -ItemType Directory -Path $temp
    $copy = Join-Path $temp 'inventory.mdb'
    $app = $db = $null
    $opened = $false
    $fingerprint = HashFile $Source
    try {
        Copy-Item -LiteralPath $Source -Destination $copy
        if ((HashFile $copy) -ne $fingerprint) { throw 'Inventory copy hash mismatch.' }
        $app = New-Object -ComObject 'Access.Application.11'
        if ([string]$app.Version -notmatch '^11([.,]|$)') { throw 'Access 11.0 required.' }
        $app.AutomationSecurity = 3
        if ([int]$app.AutomationSecurity -ne 3) { throw 'Cannot disable automation macros.' }
        $app.OpenCurrentDatabase($copy, $false)
        $opened = $true
        $db = $app.CurrentDb()
        $tables = @(); $relations = @(); $queries = @(); $references = @()
        $blocked = $false
        foreach ($table in $db.TableDefs) {
            $name = [string]$table.Name
            if ($name.StartsWith('MSys',[StringComparison]::OrdinalIgnoreCase) -or $name.StartsWith('~')) { continue }
            $attrs = [long]$table.Attributes
            $linked = ($attrs -band 1610612736) -ne 0
            $entry = [ordered]@{name=$name; attributes=$attrs; linked=$linked; fields=@(); indexes=@()}
            if ($linked) {
                # Read only connection classification and the linked source's base
                # name. Do not follow links, open linked rows, or emit strings.
                $connection = [string]$table.Connect
                $entry['source_table'] = [string]$table.SourceTableName
                if (Test-ConnectionSecret $connection) { $blocked = $true; $entry['connection']='credential-bearing' }
                elseif ($connection -match '(?i)(?:^|;)DATABASE=([^;]+\.mdb)(?:;|$)' -and ($attrs -band 536870912) -eq 0) {
                    $entry['connection']='local-mdb'
                    $entry['source_filename']=[IO.Path]::GetFileName($Matches[1])
                } else { $entry['connection']='external-or-unresolved'; $blocked=$true }
                $connection = $null
            } else {
                $entry['properties'] = Read-Properties $table @('Description','ValidationRule','ValidationText','Filter','OrderBy','FilterOnLoad','OrderByOn')
                foreach ($field in $table.Fields) {
                    $entry['fields'] += [ordered]@{
                        name=[string]$field.Name; type=[int]$field.Type; size=[long]$field.Size; attributes=[long]$field.Attributes
                        properties=Read-Properties $field @('OrdinalPosition','Required','AllowZeroLength','DefaultValue','ValidationRule','ValidationText','Caption','Description','Format','DecimalPlaces','Precision','Scale','Seed','Increment','NewValues','DisplayControl','RowSourceType','RowSource','BoundColumn','ColumnCount','ColumnHeads','ColumnWidths','LimitToList')
                    }
                }
                foreach ($index in $table.Indexes) {
                    $fields = @(foreach ($field in $index.Fields) { [ordered]@{name=[string]$field.Name;attributes=[long]$field.Attributes} })
                    $entry['indexes'] += [ordered]@{name=[string]$index.Name; fields=$fields; properties=Read-Properties $index @('Primary','Unique','Required','IgnoreNulls','Foreign','Clustered')}
                }
            }
            $tables += $entry
        }
        foreach ($relation in $db.Relations) {
            $fields = @(foreach ($field in $relation.Fields) { [ordered]@{name=[string]$field.Name; foreign_name=[string]$field.ForeignName} })
            $relations += [ordered]@{name=[string]$relation.Name;table=[string]$relation.Table;foreign_table=[string]$relation.ForeignTable;attributes=[long]$relation.Attributes;fields=$fields}
        }
        foreach ($query in $db.QueryDefs) {
            $entry = [ordered]@{name=[string]$query.Name;type=[int]$query.Type}
            $connection = [string]$query.Connect
            if ($connection) { $entry['external_connection']=$true; $blocked=$true }
            $connection = $null
            $queries += $entry
        }
        foreach ($ref in $app.References) {
            $entry = [ordered]@{}
            foreach ($name in @('Name','Guid','Major','Minor','BuiltIn','IsBroken')) {
                try { $entry[$name] = [string]$ref.$name } catch { $entry[$name] = $null }
            }
            $references += $entry
        }
        $inventory = [ordered]@{
            format='linaccess-access11-inventory-v1'; source_sha256=$fingerprint; access_version=[string]$app.Version
            tables=$tables; relations=$relations; queries=$queries; references=$references
            startup=Read-Properties $db @('StartupForm','StartupShowDBWindow','StartupShowStatusBar','AllowFullMenus','AllowBuiltinToolbars','AllowShortcutMenus','AllowSpecialKeys','AllowBypassKey','AppTitle','UseMDIMode')
            external_or_credential_connection=$blocked
        }
        WriteJson $Destination $inventory
        return $inventory
    } finally {
        if ($null -ne $db) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) } catch {} }
        if ($null -ne $app) {
            if ($opened) { try { $app.CloseCurrentDatabase() } catch {} }
            try { $app.Quit(2) } catch {}
            try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch {}
        }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue
        if ((HashFile $Source) -ne $fingerprint) { throw 'Inventory source changed unexpectedly.' }
    }
}
# Reuse only explicitly selected, completed exports. Every copied file must
# agree with the original inventory / Bridge manifest and must be an ordinary
# file inside its database directory. The old payload is never modified.
function Assert-PlainPath([string]$Path) {
    $item=Get-Item -LiteralPath $Path -Force
    if(($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0){throw 'Reparse points are not accepted in an export.'}
}
function Read-CompletedPayload([string]$Root,[string]$CopyTo) {
    $Root=(Get-Item -LiteralPath $Root).FullName
    Assert-PlainPath $Root
    $folders=@(Get-ChildItem -LiteralPath $Root -Directory | Where-Object {$_.Name -match '^database-\d{3,}$'} | Sort-Object Name)
    if($folders.Count -eq 0){throw 'No completed database export directories found.'}
    $results=@();$links=@();$blocked=$false
    foreach($folder in $folders){
        Assert-PlainPath $folder.FullName
        $bridge=Join-Path $folder.FullName 'bridge'
        $manifestPath=Join-Path $bridge 'manifest.json'
        $inventoryPath=Join-Path $folder.FullName 'access11-inventory.json'
        foreach($path in @($bridge,$manifestPath,$inventoryPath)){Assert-PlainPath $path}
        $manifest=Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
        $inventory=Get-Content -LiteralPath $inventoryPath -Raw | ConvertFrom-Json
        $name=[string]$manifest.source.filename
        if($manifest.format -ne 'linaccess-bridge-v1' -or $inventory.format -ne 'linaccess-access11-inventory-v1' -or
            $manifest.access.version -notmatch '^11([.,]|$)' -or $inventory.access_version -notmatch '^11([.,]|$)' -or
            [IO.Path]::GetFileName($name) -cne $name -or [IO.Path]::GetExtension($name) -ne '.mdb'){throw 'Completed export identity invalid.'}
        $raw=Join-Path $folder.FullName $name;Assert-PlainPath $raw;$hash=HashFile $raw
        if($hash -ne $manifest.source.sha256 -or $hash -ne $inventory.source_sha256){throw 'Completed MDB hash mismatch.'}
        if($inventory.external_or_credential_connection){$blocked=$true}
        foreach($table in $inventory.tables){
            if($table.linked -and $table.connection -eq 'local-mdb'){
                $links+= [ordered]@{database=$name;table=$table.name;source_filename=$table.source_filename}
            }
        }
        $destination=Join-Path $CopyTo $folder.Name
        $destinationBridge=Join-Path $destination 'bridge'
        $null=New-Item -ItemType Directory -Path $destinationBridge
        Copy-Item -LiteralPath $raw -Destination (Join-Path $destination $name)
        Copy-Item -LiteralPath $inventoryPath -Destination (Join-Path $destination 'access11-inventory.json')
        Copy-Item -LiteralPath $manifestPath -Destination (Join-Path $destinationBridge 'manifest.json')
        if((HashFile (Join-Path $destination $name)) -ne $hash -or
            (HashFile (Join-Path $destination 'access11-inventory.json')) -ne (HashFile $inventoryPath) -or
            (HashFile (Join-Path $destinationBridge 'manifest.json')) -ne (HashFile $manifestPath)){throw 'Recovered copy hash mismatch.'}
        $seen=@{}
        foreach($obj in $manifest.objects){
            if(!$obj.file){continue}
            $relative=[string]$obj.file
            if($relative -notmatch '^objects/[A-Za-z0-9._-]+$' -or $seen.ContainsKey($relative)){throw 'Unexpected or duplicate Bridge object path.'}
            $seen[$relative]=$true
            $source=Join-Path $bridge $relative
            Assert-PlainPath (Split-Path -Parent $source);Assert-PlainPath $source
            if((HashFile $source) -ne $obj.sha256){throw 'Completed Bridge object hash mismatch.'}
            $target=Join-Path $destinationBridge $relative
            $null=New-Item -ItemType Directory -Path (Split-Path -Parent $target) -Force
            Copy-Item -LiteralPath $source -Destination $target
            if((HashFile $target) -ne $obj.sha256){throw 'Recovered Bridge object hash mismatch.'}
        }
        $results+= [ordered]@{folder=$folder.Name;filename=$name;sha256=$hash;objects=@($manifest.objects).Count;failed=@($manifest.objects|Where-Object {$_.status -in @('failed','unavailable')}).Count}
    }
    $names=@($results|ForEach-Object {$_.filename})
    $missing=@($links|Where-Object {$names -notcontains $_.source_filename})
    return [ordered]@{databases=$results;missing=$missing;blocked=$blocked}
}
# Access 2003 can terminate the entire PowerShell host with an unmanaged
# access violation. Run the optional synthetic reference in its own bounded
# process. Normal failure / timeout / crash cannot discard the MDB exports.
function Invoke-IsolatedReference([string]$Script,[string]$WorkRoot,[string]$Destination) {
    $stdout=Join-Path $WorkRoot 'reference-stdout.json';$stderr=Join-Path $WorkRoot 'reference-stderr.txt'
    $process=$null
    try {
        $exe=Join-Path $PSHOME 'powershell.exe'
        $process=Start-Process -FilePath $exe -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',('"'+$Script+'"')) -NoNewWindow -PassThru -RedirectStandardOutput $stdout -RedirectStandardError $stderr
        if(!$process.WaitForExit(90000)){
            $process.Kill();$process.WaitForExit();throw 'Reference process timed out.'
        }
        if($process.ExitCode -ne 0){throw 'Reference process failed or crashed.'}
        $reference=Get-Content -LiteralPath $stdout -Raw | ConvertFrom-Json
        if($reference.access_version -notmatch '^11([.,]|$)'){throw 'Reference version mismatch.'}
        WriteJson $Destination $reference
        return 'read'
    }catch{
        $exitCode=$null
        if($null -ne $process -and $process.HasExited){$exitCode=$process.ExitCode}
        WriteJson $Destination ([ordered]@{status='unavailable';reason='isolated_reference_failed';exit_code=$exitCode;hresult=[int]$_.Exception.HResult})
        return 'unavailable'
    }finally{if($null -ne $process){$process.Dispose()}}
}
function New-VerifiedArchive([string]$Root,[string]$Archive) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $files = @(Get-ChildItem -LiteralPath $Root -File -Recurse -Force | ForEach-Object {
        [ordered]@{path=$_.FullName.Substring($Root.Length+1).Replace('\','/');bytes=$_.Length;sha256=HashFile $_.FullName}
    })
    WriteJson (Join-Path $Root 'SHA256SUMS.json') $files
    [IO.Compression.ZipFile]::CreateFromDirectory($Root,$Archive,[IO.Compression.CompressionLevel]::Optimal,$false)
    $zip = [IO.Compression.ZipFile]::OpenRead($Archive)
    try {
        $expected = @{}; foreach($file in $files){$expected[$file.path]=$file.sha256}
        $expected['SHA256SUMS.json']=HashFile (Join-Path $Root 'SHA256SUMS.json')
        $seen = @{}
        foreach ($entry in $zip.Entries) {
            $entryPath=$entry.FullName.Replace('\','/')
            if ($entryPath.EndsWith('/')) { continue }
            if (!$expected.ContainsKey($entryPath) -or $seen.ContainsKey($entryPath)) { throw 'Unexpected or duplicate archive entry.' }
            $stream=$entry.Open();$sha=[Security.Cryptography.SHA256]::Create()
            try { $digest=([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','').ToLowerInvariant() }
            finally {$stream.Dispose();$sha.Dispose()}
            if($digest -ne $expected[$entryPath]) {throw 'Archive entry hash mismatch.'}
            $seen[$entryPath]=$true
        }
        if($seen.Count -ne $expected.Count){throw 'Archive entries missing.'}
    } finally {$zip.Dispose()}
    return (HashFile $Archive)
}
function Invoke-Git([string]$Directory,[string[]]$Arguments) {
    & git -C $Directory @Arguments
    if($LASTEXITCODE -ne 0){throw ('Git failed (exit '+$LASTEXITCODE+'). The local ZIP is retained.')}
}
function Copy-ArchiveForGit([string]$Archive,[string]$Destination) {
    $item=Get-Item -LiteralPath $Archive
    if($item.Length -gt 1800MB) {throw 'Archive exceeds the safe Git transfer limit; local ZIP retained.'}
    $parts=@()
    if($item.Length -le 90MB) {
        $name=$item.Name;Copy-Item -LiteralPath $Archive -Destination (Join-Path $Destination $name)
        $parts+= [ordered]@{name=$name;bytes=$item.Length;sha256=HashFile (Join-Path $Destination $name)}
    } else {
        $reader=[IO.File]::OpenRead($Archive);$buffer=New-Object byte[] (1MB)
        try {
            $index=0
            while($reader.Position -lt $reader.Length) {
                $name=('archive.zip.part{0:D3}' -f $index);$index++;$path=Join-Path $Destination $name
                $writer=[IO.File]::Create($path);$remaining=[Math]::Min(45MB,$reader.Length-$reader.Position)
                try {while($remaining -gt 0){$n=$reader.Read($buffer,0,[int][Math]::Min($buffer.Length,$remaining));if($n -le 0){throw 'Short archive read.'};$writer.Write($buffer,0,$n);$remaining-=$n}}finally{$writer.Dispose()}
                $parts+=[ordered]@{name=$name;bytes=(Get-Item -LiteralPath $path).Length;sha256=HashFile $path}
            }
        }finally{$reader.Dispose()}
    }
    WriteJson (Join-Path $Destination 'archive.json') ([ordered]@{filename=$item.Name;bytes=$item.Length;sha256=HashFile $Archive;parts=$parts})
}
function Publish-Archive([string]$Archive,[string]$Remote,[string]$Branch,[string]$WorkRoot,[string]$Id) {
    $null=Get-Command git -ErrorAction Stop
    $checkout=Join-Path $WorkRoot 'git-upload'
    $null=New-Item -ItemType Directory -Path $checkout
    Invoke-Git $checkout @('init','--quiet')
    Invoke-Git $checkout @('remote','add','origin',$Remote)
    $existing=@(Invoke-Git $checkout @('ls-remote','--heads','origin',('refs/heads/'+$Branch)))
    if($existing.Count -gt 0) {
        Invoke-Git $checkout @('fetch','--no-tags','--depth=1','origin',('refs/heads/'+$Branch))
        Invoke-Git $checkout @('checkout','-b',$Branch,'FETCH_HEAD')
    } else { Invoke-Git $checkout @('symbolic-ref','HEAD',('refs/heads/'+$Branch)) }
    $relative='handoffs/'+$Id
    $destination=Join-Path $checkout $relative
    $null=New-Item -ItemType Directory -Path $destination
    Copy-ArchiveForGit $Archive $destination
    Invoke-Git $checkout @('add','--',$relative)
    Invoke-Git $checkout @('-c','user.name=LinAccess Test Export','-c','user.email=linaccess-export@example.invalid','commit','-m',('Access 2003 test handoff '+$Id))
    Invoke-Git $checkout @('push','origin',('HEAD:refs/heads/'+$Branch))
    $local=(@(Invoke-Git $checkout @('rev-parse','HEAD')) | Select-Object -Last 1).Trim()
    $remoteHead=(@(Invoke-Git $checkout @('ls-remote','--heads','origin',('refs/heads/'+$Branch))) | Select-Object -Last 1)
    if(-not $remoteHead -or ($remoteHead -split '\s+')[0] -ne $local){throw 'Upload not confirmed; local ZIP and commit retained.'}
    Write-Host ('Git upload verified at '+$local)
}
function Get-Tools([string]$Directory) {
    $null=New-Item -ItemType Directory -Path $Directory
    [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12
    foreach($name in $toolHashes.Keys) {
        $path=Join-Path $Directory $name
        $local=Join-Path $PSScriptRoot $name
        if((Test-Path -LiteralPath $local -PathType Leaf) -and (HashFile $local) -eq $toolHashes[$name]){Copy-Item -LiteralPath $local -Destination $path}
        else {Invoke-WebRequest -UseBasicParsing -Uri ('https://raw.githubusercontent.com/BlueDragon4251/LinAccess/'+$toolRevision+'/bridge/'+$name) -OutFile $path}
        if((HashFile $path) -ne $toolHashes[$name]) {throw 'Pinned helper checksum mismatch; no script executed.'}
    }
}
if($SelfTest) {
    $test=Join-Path ([IO.Path]::GetTempPath()) ('linaccess-handoff-test-'+[guid]::NewGuid().ToString('N'))
    $root=Join-Path $test 'payload';$null=New-Item -ItemType Directory -Path $root
    try {
        [IO.File]::WriteAllText((Join-Path $root 'synthetic.mdb'),'no real database')
        $zip=Join-Path $test 'synthetic.zip';$digest=New-VerifiedArchive $root $zip
        if($digest -ne (HashFile $zip)){throw 'Self-test hash mismatch.'}
        $bare=Join-Path $test 'remote.git';$null=New-Item -ItemType Directory -Path $bare
        Invoke-Git $bare @('init','--bare','--quiet')
        $upload=Join-Path $test 'first';$null=New-Item -ItemType Directory -Path $upload
        Publish-Archive $zip $bare $branch $upload 'synthetic-first'
        $upload=Join-Path $test 'second';$null=New-Item -ItemType Directory -Path $upload
        Publish-Archive $zip $bare $branch $upload 'synthetic-second'
        $paths=@(Invoke-Git $bare @('ls-tree','-r','--name-only',('refs/heads/'+$branch)))
        if($paths.Count -ne 4 -or -not ($paths -contains 'handoffs/synthetic-first/archive.json') -or -not ($paths -contains 'handoffs/synthetic-second/synthetic.zip')){throw 'History-preserving Git upload test failed.'}
        $previous=Join-Path $test 'previous';$dbdir=Join-Path $previous 'database-001'
        $bridge=Join-Path $dbdir 'bridge';$objects=Join-Path $bridge 'objects'
        $null=New-Item -ItemType Directory -Path $objects
        $raw=Join-Path $dbdir 'synthetic.mdb';[IO.File]::WriteAllText($raw,'synthetic only')
        $obj=Join-Path $objects '000001_form.txt';[IO.File]::WriteAllText($obj,'test form')
        $hash=HashFile $raw
        WriteJson (Join-Path $bridge 'manifest.json') ([ordered]@{format='linaccess-bridge-v1';access=@{version='11.0'};source=@{filename='synthetic.mdb';sha256=$hash};objects=@(@{file='objects/000001_form.txt';sha256=HashFile $obj;status='source_only'})})
        WriteJson (Join-Path $dbdir 'access11-inventory.json') ([ordered]@{format='linaccess-access11-inventory-v1';source_sha256=$hash;access_version='11.0';external_or_credential_connection=$false;tables=@()})
        $recovered=Join-Path $test 'recovered';$null=New-Item -ItemType Directory -Path $recovered
        $summary=Read-CompletedPayload $previous $recovered
        if($summary.databases.Count -ne 1 -or $summary.databases[0].sha256 -ne $hash -or $summary.blocked){throw 'Recovery self-test failed.'}
        $null=New-VerifiedArchive $recovered (Join-Path $test 'recovered.zip')
        [IO.File]::AppendAllText($obj,'tampered')
        $rejected=$false
        try{$null=Read-CompletedPayload $previous (Join-Path $test 'reject')}catch{$rejected=$true}
        if(!$rejected){throw 'Recovery accepted a corrupted Bridge object.'}
        Write-Host 'Recovered original files, verified ZIP, and rejected changed source.'
        Write-Host 'Archive and two non-forced local Git uploads passed.'
    } finally {Remove-Item -LiteralPath $test -Recurse -Force -ErrorAction SilentlyContinue}
    return
}
if([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT -or [IntPtr]::Size -ne 4) {
    throw 'Use 32-bit Windows PowerShell with Microsoft Access 2003 (SysWOW64).'
}
$id=[DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ')+'-'+[guid]::NewGuid().ToString('N').Substring(0,8)
$work=Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) $id
$payload=Join-Path $work 'payload';$null=New-Item -ItemType Directory -Path $payload
if($ResumeExport){
    if($DatabasePath){throw 'Choose either ResumeExport or DatabasePath.'}
    $resume=(Resolve-Path -LiteralPath $ResumeExport).ProviderPath
    Assert-PlainPath $resume
    if(Test-Path -LiteralPath (Join-Path $resume 'payload') -PathType Container){$resume=Join-Path $resume 'payload'}
    $recovered=Read-CompletedPayload $resume $payload
    $results=$recovered.databases;$missing=$recovered.missing;$blocked=$recovered.blocked
    Write-Host ('Recovered completed exports: '+$results.Count)
    WriteJson (Join-Path $payload 'access11-reference.json') ([ordered]@{status='unavailable';reason='resume_without_reference'})
    $referenceStatus='unavailable'
}else{
    if(-not $DatabasePath) {
        Add-Type -AssemblyName System.Windows.Forms
        $picker=New-Object Windows.Forms.OpenFileDialog
        $picker.Filter='Access 2003 databases (*.mdb)|*.mdb'
        $picker.Multiselect=$true;$picker.Title='Select all TEST databases, including any linked MDB files'
        if($picker.ShowDialog() -ne [Windows.Forms.DialogResult]::OK) {return}
        $DatabasePath=@($picker.FileNames);$picker.Dispose()
    }
    $sources=@(foreach($name in $DatabasePath){
        $path=(Resolve-Path -LiteralPath $name).ProviderPath
        if(-not (Test-Path -LiteralPath $path -PathType Leaf) -or [IO.Path]::GetExtension($path) -ne '.mdb'){throw 'Only explicitly selected MDB files are accepted.'}
        $path
    })
    $sources=@($sources | Select-Object -Unique)
    if($sources.Count -eq 0){throw 'No test databases selected.'}
    $toolsDir=Join-Path $work 'verified-tools';Get-Tools $toolsDir
    $results=@();$blocked=$false;$missing=@();$n=0
    foreach($source in $sources) {
        $n++;$name=[IO.Path]::GetFileName($source);Write-Host ('Exporting '+$name)
        $folder=Join-Path $payload ('database-{0:D3}' -f $n);$null=New-Item -ItemType Directory -Path $folder
        $hash=HashFile $source;$raw=Join-Path $folder $name;Copy-Item -LiteralPath $source -Destination $raw
        if((HashFile $raw) -ne $hash){throw 'Copied database hash mismatch.'}
        $inventory=Get-AccessInventory $raw (Join-Path $folder 'access11-inventory.json')
        if($inventory.external_or_credential_connection){$blocked=$true}
        foreach($table in $inventory.tables) {
            if($table.linked -and $table.connection -eq 'local-mdb' -and -not (@($sources | ForEach-Object {[IO.Path]::GetFileName($_)}) -contains $table.source_filename)) {
                $missing+= [ordered]@{database=$name;table=$table.name;source_filename=$table.source_filename}
            }
        }
        $export=Join-Path $folder 'bridge'
        & (Join-Path $toolsDir 'Export-LinAccessBridge.ps1') -DatabasePath $raw -OutputDirectory $export -AccessProgId Access.Application.11 -RequiredAccessMajorVersion 11 -IncludeQueryMetadata -IncludeReportMetadata
        $manifest=Get-Content -LiteralPath (Join-Path $export 'manifest.json') -Raw | ConvertFrom-Json
        if($manifest.source.sha256 -ne $hash -or $manifest.access.version -notmatch '^11([.,]|$)'){throw 'Bridge/source identity mismatch.'}
        foreach($obj in $manifest.objects) {
            if($obj.file) {
                $objectPath=[IO.Path]::GetFullPath((Join-Path $export $obj.file))
                if(-not $objectPath.StartsWith($export+[IO.Path]::DirectorySeparatorChar,[StringComparison]::OrdinalIgnoreCase) -or (HashFile $objectPath) -ne $obj.sha256){throw 'Bridge object checksum or path mismatch.'}
            }
        }
        if((HashFile $source) -ne $hash -or (HashFile $raw) -ne $hash){throw 'An original MDB changed; stop and retry from a closed test database.'}
        $results += [ordered]@{folder=[IO.Path]::GetFileName($folder);filename=$name;sha256=$hash;objects=@($manifest.objects).Count;failed=@($manifest.objects|Where-Object {$_.status -in @('failed','unavailable')}).Count}
    }
    if($SkipReference){
        WriteJson (Join-Path $payload 'access11-reference.json') ([ordered]@{status='unavailable';reason='skipped_by_request'})
        $referenceStatus='unavailable'
    }else{
        $referenceStatus=Invoke-IsolatedReference (Join-Path $toolsDir 'Test-LinAccessReference.ps1') $work (Join-Path $payload 'access11-reference.json')
    }
}
WriteJson (Join-Path $payload 'handoff.json') ([ordered]@{format='linaccess-handoff-v1';id=$id;tool_revision=$toolRevision;databases=$results;missing_linked_databases=$missing;reference_status=$referenceStatus;external_or_credential_connection=$blocked})
$archive=Join-Path $work ('LinAccess-Handoff-'+$id+'.zip')
$digest=New-VerifiedArchive $payload $archive
Write-Host ('Verified ZIP: '+$archive)
Write-Host ('SHA256: '+$digest)
Write-Host ('Missing linked sources: '+$missing.Count+'; reference: '+$referenceStatus)
if($NoUpload){return}
if($blocked) {Write-Warning 'External or credential-bearing connection found. Public Git upload skipped. Review the local ZIP and prepare a test-only source; no connection string was printed.';return}
Write-Host 'PUBLIC repository: BlueDragon4251/LinAccess, branch fixtures/access2003-handoff.'
Write-Host 'The ZIP contains full selected MDB files (including data and hidden content), source, SQL and VBA. Only publish reviewed synthetic test data with no real credentials.'
if((Read-Host 'Type PUBLIC TEST ONLY to upload this verified ZIP') -cne 'PUBLIC TEST ONLY'){Write-Host 'Upload skipped; local ZIP retained.';return}
Publish-Archive $archive $repository $branch $work $id
Write-Host ('https://github.com/BlueDragon4251/LinAccess/tree/'+$branch+'/handoffs/'+$id)
