#Requires -Version 5.1
[CmdletBinding()]
param([string]$BridgeScript = (Join-Path $PSScriptRoot 'Export-LinAccessBridge.ps1'))
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
# Load just the real read helper; do not invoke the exporter or Access.
$tokens = $null; $errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($BridgeScript, [ref]$tokens, [ref]$errors)
if ($errors.Count -ne 0) { throw 'Bridge syntax invalid.' }
$reader = @($ast.FindAll({param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Read-ReportGroupSlot'}, $false))
if ($reader.Count -ne 1) { throw 'Expected exactly one report-group reader.' }
. ([scriptblock]::Create($reader[0].Extent.Text))
function Assert-Condition([bool]$Condition, [string]$Message) { if (!$Condition) { throw $Message } }
Add-Type -TypeDefinition @'
using System;
using System.Runtime.CompilerServices;
public sealed class GroupProbeLevel {
    public string ControlSource { get { return "test group"; } }
    public bool SortOrder { get { return true; } }
    public bool GroupHeader { get { return true; } }
    public bool GroupFooter { get { return false; } }
    public int GroupOn { get { return 2; } }
    public int GroupInterval { get { return 3; } }
    public int KeepTogether { get { return 1; } }
}
public sealed class GroupProbeIndexed {
    [IndexerName("GroupLevel")]
    public GroupProbeLevel this[int index] {
        get { if(index != 2) throw new ArgumentOutOfRangeException("index"); return new GroupProbeLevel(); }
    }
}
'@
$direct = [pscustomobject]@{}
$direct | Add-Member -MemberType ScriptMethod -Name GroupLevel -Value { param($Index) if($Index -ne 2){ throw 'Not available' }; return [GroupProbeLevel]::new() }
$first = Read-ReportGroupSlot $direct 2
Assert-Condition ($first.status -eq 'read' -and $first.accessor -eq 'direct' -and $first.control_source -eq 'test group' -and $first.group_on -eq 2 -and $first.group_interval -eq 3 -and $first.keep_together -eq 1 -and $first.sort_order -and $first.group_header -and !$first.group_footer) 'Direct group read failed.'
$reflection = [GroupProbeIndexed]::new()
# Force the adapted method to fail, leaving the underlying indexed property.
$reflection | Add-Member -MemberType ScriptMethod -Name GroupLevel -Value { param($Index) throw 'Adapted accessor refused' } -Force
$second = Read-ReportGroupSlot $reflection 2
Assert-Condition ($second.status -eq 'read' -and $second.accessor -eq 'reflection') 'Reflection fallback did not read an indexed property.'
foreach($property in @('index','control_source','sort_order','group_header','group_footer','group_on','group_interval','keep_together')) {
    Assert-Condition ($first.$property -ceq $second.$property) ('Read result differed for '+$property)
}
$missing = Read-ReportGroupSlot $reflection 8
Assert-Condition ($missing.status -eq 'unavailable' -and $missing.direct_stage -eq 'GroupLevel' -and $missing.dispatch_stage -eq 'GroupLevel' -and $null -ne $missing.dispatch_hresult -and $missing.stage -eq 'GroupLevel' -and $null -eq $missing.PSObject.Properties['control_source']) 'An unavailable slot was incorrectly interpreted.'
$nullProperty = [pscustomobject]@{}
$nullProperty | Add-Member -MemberType ScriptMethod -Name GroupLevel -Value { param($Index) return [pscustomobject]@{ControlSource = $null} }
$missing = Read-ReportGroupSlot $nullProperty 2
Assert-Condition ($missing.status -eq 'unavailable' -and $missing.direct_stage -eq 'ControlSource') 'Null was incorrectly interpreted as metadata.'
# These invalid selections must fail before even resolving the database path.
try {
    & $BridgeScript -DatabasePath 'nonexistent-test.mdb' -OutputDirectory 'nonexistent-report-output' -ReportNames 'A'
    throw 'Wrong scope was accepted.'
} catch { if ($_.Exception.Message -notlike 'ReportNames requires*') { throw } }
try {
    & $BridgeScript -DatabasePath 'nonexistent-test.mdb' -OutputDirectory 'nonexistent-report-output' -ReportMetadataOnly -ReportNames @('A','a')
    throw 'Duplicate selection was accepted.'
} catch { if ($_.Exception.Message -notlike 'Empty or duplicate report selection*') { throw } }
Write-Host 'Report group direct/indexed fallback, unavailable-slot and selection tests passed (no Access COM).'
