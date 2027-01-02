#Requires -Version 5.1
<#
Read-only reference for the exact synthetic Access 11 handoff.
Reads only design-level FormatConditions, not recordsets or control values.
Never opens the original database or runs its VBA. No automatic upload.
#>
[CmdletBinding()]
param(
    [string]$HandoffZip,
    [string]$OutputDirectory,
    [switch]$SelfTest
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$expectedArchiveHash = '99391a8e43df3016982f714e56345a9e736fb7bde41a5709df3181a4abbec7ac'
$expectedDatabaseHash = 'd9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102'
$targets = @(
    @{kind='form';name='frmGeldentnahmeGrund';controls=@('ID','Geldeinlagegrund','BuTyp','AdrID','ArtNrGrund')}
    @{kind='form';name='Münzliste';controls=@('KaDiffTmp')}
    @{kind='form';name='frmBon';controls=@('MengeInterim','PreisInterim')}
    @{kind='form';name='frmGeldeinlageGrund';controls=@('ID','Geldeinlagegrund','BuTyp','AdrID','ArtNrGrund')}
    @{kind='form';name='frmRegistrierkasse';controls=@('Betrag','GegebenDisp','Rueckgeld')}
    @{kind='report';name='Tagesberichte alle Tage gruppiert';controls=@('LottoEin','LottoAus','Text50','Text51')}
    @{kind='report';name='Tagesbericht';controls=@('LottoEin','LottoAus','Text50','Text51')}
    @{kind='report';name='Druck A4 Auswahl';controls=@('Summe von Summe1')}
    @{kind='report';name='Druck ltzte Re A4';controls=@('Summe von Summe1')}
    @{kind='report';name='Druck ltzte Re Bon';controls=@('Summe von Summe1')}
    @{kind='report';name='DruckBonReSearch';controls=@('Summe von Summe1')}
    @{kind='report';name='Kassenbericht';controls=@('LottoEin','LottoAus','Text50','Text51')}
)
function HashFile([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() }
function Release-Reference($Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Value)
    }
}
function Read-Integer($Value,[long]$Minimum,[long]$Maximum) {
    if ($null -eq $Value -or $Value -is [DBNull] -or
        ($Value -isnot [byte] -and $Value -isnot [int16] -and $Value -isnot [int32] -and $Value -isnot [int64] -and $Value -isnot [uint16] -and $Value -isnot [uint32])) {
        throw 'Expected an integer property.'
    }
    $number=[long]$Value
    if ($number -lt $Minimum -or $number -gt $Maximum) { throw 'Integer property out of range.' }
    return $number
}
function Read-Boolean($Value) {
    # Never use PowerShell truthiness for a string or missing COM value.
    if ($Value -is [bool]) { return $Value }
    if ($Value -is [int16] -or $Value -is [int32]) {
        if ($Value -eq -1 -or $Value -eq 1) { return $true }
        if ($Value -eq 0) { return $false }
    }
    throw 'Expected a Boolean property.'
}
function Read-Expression($Value) {
    if ($null -eq $Value) { return [ordered]@{managed_type='NullReference';value=$null} }
    if ($Value -is [DBNull]) { return [ordered]@{managed_type='DBNull';value=$null} }
    $culture=[Globalization.CultureInfo]::InvariantCulture
    if ($Value -is [string]) {
        if ($Value.Length -gt 4096 -or $Value.Contains([char]0)) { throw 'Expression string exceeds bound.' }
        return [ordered]@{managed_type='String';value=$Value}
    }
    if ($Value -is [bool]) { return [ordered]@{managed_type='Boolean';value=$Value} }
    if ($Value -is [datetime]) { return [ordered]@{managed_type='DateTime';value=$Value.ToString('o',$culture)} }
    if ($Value -is [double] -or $Value -is [single]) {
        $number=[double]$Value
        if ([double]::IsNaN($number) -or [double]::IsInfinity($number)) { throw 'Non-finite expression.' }
        return [ordered]@{managed_type=$Value.GetType().Name;value=$Value.ToString('R',$culture)}
    }
    if ($Value -is [decimal] -or $Value -is [byte] -or $Value -is [int16] -or $Value -is [int32] -or $Value -is [int64]) {
        return [ordered]@{managed_type=$Value.GetType().Name;value=$Value.ToString($culture)}
    }
    throw 'Unsupported expression Variant.'
}
function Read-ConditionalRule($Rule,[int]$Index) {
    $type=Read-Integer $Rule.Type 0 2
    $operator=$null; $first=$null; $second=$null
    if ($type -eq 0) {
        $operator=Read-Integer $Rule.Operator 0 7
        $first=Read-Expression $Rule.Expression1
        if ($operator -eq 0 -or $operator -eq 1) { $second=Read-Expression $Rule.Expression2 }
    } elseif ($type -eq 1) {
        $first=Read-Expression $Rule.Expression1
    }
    return [ordered]@{
        index=$Index;type=$type;operator=$operator;expression1=$first;expression2=$second
        fore_color=(Read-Integer $Rule.ForeColor -2147483648 2147483647)
        back_color=(Read-Integer $Rule.BackColor -2147483648 2147483647)
        font_bold=(Read-Boolean $Rule.FontBold)
        font_italic=(Read-Boolean $Rule.FontItalic)
        font_underline=(Read-Boolean $Rule.FontUnderline)
        enabled=(Read-Boolean $Rule.Enabled)
    }
}
# Access 11 can reject a named COM Item lookup even when the design
# object itself opened. Fall back only to a fully observed bounded numeric
# enumeration, and retain exactly one matching Name. No data/control values.
function Find-ExactDesignControl($Controls,[string]$Name) {
    $candidate=$null; $selected=$null
    try {
        try {
            $candidate=$Controls.Item($Name)
            if ($null -ne $candidate) {
                $selected=$candidate; $candidate=$null
            }
        } catch { } finally { Release-Reference $candidate; $candidate=$null }
        if ($null -eq $selected) {
            $count=Read-Integer $Controls.Count 0 4096
            for ($index=0;$index -lt $count;$index++) {
                try {
                    $candidate=$Controls.Item([int]$index)
                    if ($null -eq $candidate) { throw 'Unavailable numbered design control.' }
                    $actual=[string]$candidate.Name
                    if ([string]::IsNullOrWhiteSpace($actual)) { throw 'Missing numbered design control name.' }
                    if ($actual -ceq $Name) {
                        if ($null -ne $selected) { throw 'Duplicate exact design control.' }
                        $selected=$candidate; $candidate=$null
                    }
                } finally { Release-Reference $candidate; $candidate=$null }
            }
        }
        if ($null -eq $selected) { throw 'Exact design control not found.' }
        $result=$selected; $selected=$null
        return ,$result
    } finally { Release-Reference $selected }
}
function Read-ConditionalControl($Control,[string]$Name) {
    $conditions=$null; $stage='FormatConditions'
    $rules=New-Object 'System.Collections.Generic.List[object]'
    try {
        $conditions=$Control.FormatConditions
        if ($null -eq $conditions) { throw 'Missing collection.' }
        $stage='Count'
        $count=Read-Integer $conditions.Count 0 3
        for ($index=0;$index -lt $count;$index++) {
            $rule=$null
            try {
                $stage='Item'
                $rule=$conditions.Item($index)
                if ($null -eq $rule) { throw 'Missing item.' }
                $stage='RuleProperties'
                $rules.Add((Read-ConditionalRule $rule $index))
            } finally { Release-Reference $rule }
        }
        $status='read';if ($count -eq 0) { $status='read_empty' }
        return [ordered]@{control=$Name;status=$status;count=$count;rules=@($rules.ToArray())}
    } catch {
        # No partial rule list is promoted as a successful read.
        return [ordered]@{control=$Name;status='unavailable';stage=$stage;hresult=('0x{0:X8}' -f $_.Exception.HResult)}
    } finally { Release-Reference $conditions }
}
# Do not call this variable $matches: PowerShell's automatic $Matches
# is overwritten by a successful regular expression match, regardless
# of the variable's capitalization. Keep the manifest object separate.
function Set-TargetSourceHashes($Manifest,[object[]]$TargetList) {
    foreach ($target in $TargetList) {
        $manifestEntries=@($Manifest.objects | Where-Object {$_.kind -eq $target.kind -and $_.name -ceq $target.name -and $_.status -eq 'source_only'})
        if ($manifestEntries.Count -ne 1) { throw 'Pinned source identity missing or ambiguous.' }
        $entry=$manifestEntries[0]
        if ($null -eq $entry.PSObject.Properties['sha256'] -or $null -eq $entry.PSObject.Properties['file']) { throw 'Pinned source hash or path missing.' }
        $digest=[string]$entry.sha256
        $file=([string]$entry.file).Replace('\','/')
        if ($digest -cnotmatch '^[a-f0-9]{64}$' -or $file -cnotmatch '^objects/[0-9]+_(form|report)\.txt$') { throw 'Pinned source hash or path invalid.' }
        $target['source_hash']=$digest
        $target['source_file']=$file
    }
}
function Get-ArchiveEntry($Archive,[string]$Name) {
    $entries=@($Archive.Entries | Where-Object {$_.FullName.Replace('\','/') -ceq $Name})
    if ($entries.Count -ne 1) { throw 'Missing or ambiguous pinned archive entry.' }
    return $entries[0]
}
function Get-ArchiveEntryHash($Entry) {
    $stream=$Entry.Open();$sha=[Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-','').ToLowerInvariant() }
    finally { $sha.Dispose();$stream.Dispose() }
}
function Read-PinnedHandoff([string]$ArchivePath,[string]$Work,[object[]]$TargetList) {
    if ((HashFile $ArchivePath) -ne $expectedArchiveHash) { throw 'Handoff ZIP fingerprint mismatch.' }
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip=[IO.Compression.ZipFile]::OpenRead($ArchivePath)
    try {
        $entry=Get-ArchiveEntry $zip 'database-002/bridge/manifest.json'
        if ($entry.Length -gt 2097152) { throw 'Manifest exceeds bound.' }
        $stream=$entry.Open()
        try {
            $reader=New-Object IO.StreamReader($stream)
            try { $manifest=ConvertFrom-Json -InputObject $reader.ReadToEnd() } finally { $reader.Dispose() }
        } finally { $stream.Dispose() }
        if ($manifest.format -ne 'linaccess-bridge-v1' -or $manifest.access.version -notmatch '^11([.,]|$)' -or $manifest.source.sha256 -ne $expectedDatabaseHash) { throw 'Pinned Access 11 manifest mismatch.' }
        Set-TargetSourceHashes $manifest $TargetList
        foreach ($target in $TargetList) {
            $entry=Get-ArchiveEntry $zip ('database-002/bridge/'+$target.source_file)
            if ($entry.Length -gt 16777216 -or (Get-ArchiveEntryHash $entry) -ne $target.source_hash) { throw 'Pinned source file fingerprint mismatch.' }
        }
        $source=Join-Path $Work 'reference.mdb'
        $entry=Get-ArchiveEntry $zip ('database-002/'+$manifest.source.filename)
        if ($entry.Length -ne 31227904) { throw 'Pinned MDB size mismatch.' }
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry,$source,$false)
        if ((HashFile $source) -ne $expectedDatabaseHash) { throw 'Pinned MDB fingerprint mismatch.' }
        return $source
    } finally { $zip.Dispose() }
}
function Assert-Test([bool]$Condition,[string]$Message) { if (!$Condition) { throw $Message } }
if ($SelfTest) {
    Assert-Test ($targets.Count -eq 12 -and @($targets | ForEach-Object {$_.controls}).Count -eq 32) 'Target inventory mismatch.'
    $r=[pscustomobject]@{Type=0;Operator=0;Expression1=[decimal]1.25;Expression2='[Upper]';ForeColor=255;BackColor=16777215;FontBold=$true;FontItalic=$false;FontUnderline=$false;Enabled=$true}
    $list=[pscustomobject]@{Count=1;Rule=$r}
    $list | Add-Member -MemberType ScriptMethod -Name Item -Value {param($index) if ($index -ne 0) { throw 'Wrong index.' }; return $this.Rule}
    $ctrl=[pscustomobject]@{FormatConditions=$list}
    $x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'read' -and $x.count -eq 1 -and $x.rules[0].expression1.managed_type -eq 'Decimal' -and $x.rules[0].expression1.value -ceq '1.25' -and $x.rules[0].expression2.value -ceq '[Upper]' -and $x.rules[0].font_bold -and !$x.rules[0].font_italic) 'Between rule mismatch.'
    $r.Type=1;$r.Expression1='[Amount] > 4';$r.Operator=99
    $x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'read' -and $null -eq $x.rules[0].operator -and $null -eq $x.rules[0].expression2) 'Expression rule interpreted an irrelevant operator.'
    $r.Type=2;$x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'read' -and $null -eq $x.rules[0].expression1) 'Focus rule interpreted an irrelevant expression.'
    $r.ForeColor=$null;$x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'unavailable' -and $null -eq $x['rules']) 'Incomplete rule was accepted.'
    $r.ForeColor=255;$r.Type=0;$r.Operator=2;$r.Expression1=$null
    $x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'read' -and $x.rules[0].expression1.managed_type -eq 'NullReference') 'Managed null was coerced to another value.'
    $list.Count=2;$x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'unavailable' -and $x.stage -eq 'Item' -and $null -eq $x['rules']) 'A partial list was accepted.'
    $list.Count=0;$x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'read_empty' -and $x.rules.Count -eq 0) 'Empty collection was misreported.'
    $list.Count=4;$x=Read-ConditionalControl $ctrl 'Amount'
    Assert-Test ($x.status -eq 'unavailable' -and $x.stage -eq 'Count') 'Non-Access-2003 rule count accepted.'
    # A name lookup failure must never force selecting a control by position.
    $lookupMock=[pscustomobject]@{Count=3;Items=@(
        [pscustomobject]@{Name='Other'},
        [pscustomobject]@{Name='Amount';FormatConditions=$list},
        [pscustomobject]@{Name='amount'}
    );FailIndex=-1}
    $lookupMock | Add-Member ScriptMethod Item {
        param($key)
        if ($key -is [string]) { throw 'Named lookup unavailable.' }
        if ([int]$key -eq $this.FailIndex) { throw 'Numbered lookup unavailable.' }
        return $this.Items[[int]$key]
    }
    $actual=Find-ExactDesignControl $lookupMock 'Amount'
    Assert-Test ($actual.Name -ceq 'Amount') 'Exact numeric fallback selected wrong control.'
    $failed=$false;try { $null=Find-ExactDesignControl $lookupMock 'Missing' } catch { $failed=$true }
    Assert-Test $failed 'Missing control guessed from position.'
    $lookupMock.Items[2].Name='Amount'
    $failed=$false;try { $null=Find-ExactDesignControl $lookupMock 'Amount' } catch { $failed=$true }
    Assert-Test $failed 'Duplicate exact name accepted.'
    $lookupMock.Items[2].Name='Last';$lookupMock.FailIndex=2
    $failed=$false;try { $null=Find-ExactDesignControl $lookupMock 'Amount' } catch { $failed=$true }
    Assert-Test $failed 'Incomplete enumeration accepted a match.'
    $lookupMock.FailIndex=-1
    $testTargets=@(@{kind='form';name='Example';controls=@('A')})
    $expected='a'*64
    $testManifest=[pscustomobject]@{objects=@([pscustomobject]@{kind='form';name='Example';status='source_only';sha256=$expected;file='objects/000001_form.txt'})}
    Set-TargetSourceHashes $testManifest $testTargets
    Assert-Test ($testTargets[0].source_hash -ceq $expected -and $testTargets[0].source_file -ceq 'objects/000001_form.txt') 'Manifest source identity was overwritten.'
    if (![string]::IsNullOrWhiteSpace($HandoffZip)) {
        $testWork=Join-Path ([IO.Path]::GetTempPath()) ('linaccess-conditional-preflight-'+[guid]::NewGuid().ToString('N'))
        $null=New-Item -ItemType Directory -Path $testWork
        try {
            $testSource=Read-PinnedHandoff (Resolve-Path -LiteralPath $HandoffZip).ProviderPath $testWork $targets
            Assert-Test ((HashFile $testSource) -eq $expectedDatabaseHash -and @($targets | Where-Object {$_.source_hash -cmatch '^[a-f0-9]{64}$'}).Count -eq 12) 'Actual pinned archive preflight failed.'
            Write-Host 'Exact handoff preflight passed: MDB and all 12 target source files verified, no Access COM.'
        } finally { Remove-Item -LiteralPath $testWork -Recurse -Force -ErrorAction SilentlyContinue }
    }
    Write-Host 'Conditional-format reader checks passed without Access COM or a database.'
    return
}
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT -or [IntPtr]::Size -ne 4) {
    throw 'Run this in 32-bit Windows PowerShell with Access 2003.'
}
if ([string]::IsNullOrWhiteSpace($HandoffZip)) { throw 'Specify the existing verified -HandoffZip.' }
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory=Join-Path ([Environment]::GetFolderPath('Desktop')) 'LinAccess-ConditionalReference'
}
if (Get-Process -Name MSACCESS -ErrorAction SilentlyContinue) { throw 'Close your open Access windows before this read-only reference.' }
$archivePath=(Resolve-Path -LiteralPath $HandoffZip).ProviderPath
if ((HashFile $archivePath) -ne $expectedArchiveHash) { throw 'Handoff ZIP fingerprint mismatch.' }
$work=Join-Path ([IO.Path]::GetTempPath()) ('linaccess-conditional-reference-'+[guid]::NewGuid().ToString('N'))
$null=New-Item -ItemType Directory -Path $work
$access=$null;$databaseOpened=$false;$observations=New-Object 'System.Collections.Generic.List[object]'
try {
    $source=Read-PinnedHandoff $archivePath $work $targets
    $access=New-Object -ComObject Access.Application.11
    $version=[string]$access.Version
    if ($version -notmatch '^11([.,]|$)') { throw 'Access 11.0 required.' }
    $access.AutomationSecurity=3
    if ([int]$access.AutomationSecurity -ne 3) { throw 'Cannot confirm disabled automation macros.' }
    $access.OpenCurrentDatabase($source,$false);$databaseOpened=$true
    $counter=0
    foreach ($target in $targets) {
        $counter++;$obj=$null;$opened=$false;$stage='SaveAsText'
        $controls=New-Object 'System.Collections.Generic.List[object]'
        $objectType=2;if ($target.kind -eq 'report') { $objectType=3 }
        try {
            $saved=Join-Path $work ('source-'+$counter+'.txt')
            $access.SaveAsText($objectType,$target.name,$saved)
            if ((HashFile $saved) -ne $target.source_hash) { throw 'Exact source export mismatch.' }
            $stage='OpenDesign'
            if ($objectType -eq 3) { $access.DoCmd.OpenReport($target.name,1,'','',1) }
            else { $access.DoCmd.OpenForm($target.name,1,'','',-1,1) }
            $opened=$true;$stage='DesignObject'
            if ($objectType -eq 3) { $obj=$access.Reports.Item($target.name) }
            else { $obj=$access.Forms.Item($target.name) }
            foreach ($controlName in $target.controls) {
                $control=$null;$controlCollection=$null
                try {
                    # The PowerShell COM adapter can mis-resolve the Controls
                    # property on some Access 11 reports. Use the actual IDispatch
                    # property getter. This keeps design-only reads and exact
                    # control-name checks unchanged.
                    $controlCollection=[System.__ComObject].InvokeMember('Controls',[Reflection.BindingFlags]::GetProperty,$null,$obj,$null)
                    $control=Find-ExactDesignControl $controlCollection $controlName
                    $controls.Add((Read-ConditionalControl $control $controlName))
                } catch {
                    $controls.Add([ordered]@{control=$controlName;status='unavailable';stage='Control';hresult=('0x{0:X8}' -f $_.Exception.HResult)})
                } finally {Release-Reference $control; Release-Reference $controlCollection}
            }
            $observations.Add([ordered]@{kind=$target.kind;name=$target.name;source_sha256=$target.source_hash;status='inspected';controls=@($controls.ToArray())})
        } catch {
            $observations.Add([ordered]@{kind=$target.kind;name=$target.name;source_sha256=$target.source_hash;status='unavailable';stage=$stage;hresult=('0x{0:X8}' -f $_.Exception.HResult)})
        } finally {
            Release-Reference $obj
            # Close only our isolated document without saving. Failure stops
            # rather than proceeding with a potentially still-open object.
            if ($opened) { $access.DoCmd.Close($objectType,$target.name,2) }
        }
    }
    $access.CloseCurrentDatabase();$databaseOpened=$false
    if ((HashFile $archivePath) -ne $expectedArchiveHash) { throw 'Original handoff changed.' }
    $result=[ordered]@{
        format='linaccess-access11-conditional-reference-v1';handoff_sha256=$expectedArchiveHash;source_sha256=$expectedDatabaseHash
        access_version=$version;view='design';records_read=$false;vba_requested=$false;objects=@($observations.ToArray())
    }
    if (!(Test-Path -LiteralPath $OutputDirectory)) { $null=New-Item -ItemType Directory -Path $OutputDirectory -Force }
    $output=Join-Path $OutputDirectory ('ConditionalReference-'+[DateTime]::UtcNow.ToString('yyyyMMddTHHmmssZ')+'-'+[guid]::NewGuid().ToString('N').Substring(0,8)+'.json')
    [IO.File]::WriteAllText($output,(ConvertTo-Json -InputObject $result -Depth 12),(New-Object Text.UTF8Encoding($false)))
    $complete=0;$empty=0;foreach ($observation in $observations) {
        if ($observation.status -ne 'inspected') { continue }
        foreach ($control in $observation.controls) {
            if ($control.status -eq 'read') {$complete++}
            elseif ($control.status -eq 'read_empty') {$empty++}
        }
    }
    Write-Host ('Readable nonempty rule collections: '+$complete+' / 32; empty collections: '+$empty)
    Write-Host ('JSON: '+$output)
    Write-Host ('SHA256: '+(HashFile $output))
    Write-Host 'Only design-level rule metadata; no database or record export, no automatic upload.'
} finally {
    if ($null -ne $access) {
        if ($databaseOpened) { try {$access.CloseCurrentDatabase()} catch {} }
        try {$access.Quit(2)} catch {}
        Release-Reference $access
    }
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
