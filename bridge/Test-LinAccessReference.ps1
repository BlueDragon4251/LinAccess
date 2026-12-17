#Requires -Version 5.1
<#
    Use a freshly created Access 2003 database. No source path, existing
    project, saved password, VBA project access or Office settings required.
    Emit a small diagnostic JSON object to the pipeline.
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'Windows with Microsoft Access 2003 is required.'
}

function Read-ReferenceValue {
    param([Parameter(Mandatory=$true)][scriptblock]$Read)
    try {
        $value = & $Read
        if ($null -eq $value -or $value -is [DBNull]) {
            return [ordered]@{ status = 'null' }
        }
        # The probe uses numbers only. Never serialize a COM object.
        return [ordered]@{
            status = 'value'
            type = $value.GetType().FullName
            value = [Convert]::ToString($value, [Globalization.CultureInfo]::InvariantCulture)
        }
    } catch {
        $detail = $_.Exception
        while ($null -ne $detail.InnerException) { $detail = $detail.InnerException }
        return [ordered]@{
            status = 'error'
            hresult = ('0x{0:X8}' -f $detail.HResult)
            message = $detail.Message
        }
    }
}

# Column is an indexed COM property, not a .NET array. Check the same
# accessor on known valid indexes before interpreting an error or null.
function Read-ReferenceColumn {
    param($Control, [int]$Index)
    Read-ReferenceValue {
        $Control.GetType().InvokeMember('Column', [Reflection.BindingFlags]::GetProperty,
            $null, $Control, [object[]]@($Index))
    }
}

$folder = Join-Path ([IO.Path]::GetTempPath()) ('LinAccess-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $folder
$path = Join-Path $folder 'probe.mdb'
$app = $db = $commands = $design = $text = $combo = $rows = $forms = $form = $controls = $null
$created = $false
try {
    $app = New-Object -ComObject 'Access.Application.11'
    $version = [string]$app.Version
    if ($version -notmatch '^11([.,]|$)') { throw 'Access 11.0 required. Check the COM registration.' }
    $app.NewCurrentDatabase($path)
    $created = $true
    $db = $app.CurrentDb()
    $commands = $app.DoCmd
    $db.Execute('CREATE TABLE [ProbeRows] ([ID] LONG PRIMARY KEY, [Amount] CURRENCY)', 128)
    $db.Execute('INSERT INTO [ProbeRows] ([ID],[Amount]) VALUES (1, CCur(1/10000))', 128)
    $rows = $db.OpenRecordset('SELECT [Amount]+CCur(1) AS [Total] FROM [ProbeRows]', 4)
    $total = Read-ReferenceValue { $rows.Fields.Item('Total').Value }
    if ($total.status -ne 'value' -or [decimal]::Parse($total.value, [Globalization.CultureInfo]::InvariantCulture) -ne 1.0001) {
        throw 'Unexpected result in the baseline Currency query.'
    }
    $rows.Close()
    $design = $app.CreateForm()
    $name = [string]$design.Name
    $combo = $app.CreateControl($name, 111, 0, '', '', 100, 100, 2400, 360) # acComboBox
    $combo.Name = 'NarrowList'
    $combo.RowSource = 'SELECT [ID],20 AS [N2],30 AS [N3],40 AS [N4],50 AS [N5],60 AS [N6],70 AS [N7],80 AS [N8],90 AS [N9],100 AS [N10],110 AS [N11] FROM [ProbeRows]'
    $combo.BoundColumn = 1
    $combo.ColumnCount = 5
    $combo.ColumnWidths = '0;0;0;1134;0'
    $text = $app.CreateControl($name, 109, 0, '', '', 100, 600, 2400, 360) # acTextBox
    $text.Name = 'EmptyAmount'
    $commands.Save(2, $name) # acForm
    $commands.Close(2, $name, 2) # acSaveNo
    $commands.OpenForm($name, 0)
    $forms = $app.Forms
    $form = $forms.Item($name)
    $controls = $form.Controls
    $list = $controls.Item('NarrowList')
    $list.Requery()
    $list.Value = 1
    if ($list.ColumnCount -ne 5 -or $list.ListCount -ne 1 -or $list.ListIndex -ne 0) {
        throw 'The reference row could not be selected.'
    }
    $fifth = Read-ReferenceColumn $list 4
    $sixth = Read-ReferenceColumn $list 5
    $list.ColumnCount = 11
    $list.Requery()
    $list.Value = 1
    $expanded = Read-ReferenceColumn $list 5
    if ($fifth.status -ne 'value' -or $fifth.value -ne '50' -or
        $expanded.status -ne 'value' -or $expanded.value -ne '60') {
        throw 'COM Column access failed on the positive controls. Result discarded.'
    }
    $nullAmount = Read-ReferenceValue { $app.Eval("CCur(Forms![$name]![EmptyAmount])") }
    $result = [ordered]@{
        format = 'linaccess-jet4-reference-v1'
        access_version = $version
        process_bits = [IntPtr]::Size * 8
        currency_plus_one = $total
        ccur_empty_control = $nullAmount
        column_4_of_5 = $fifth
        column_5_of_5 = $sixth
        column_5_of_11 = $expanded
    }
    $commands.Close(2, $name, 2)
    $result | ConvertTo-Json -Depth 4
} finally {
    if ($null -ne $app) {
        if ($created) { try { $app.CloseCurrentDatabase() } catch { Write-Warning 'Access could not close the probe database.' } }
        try { $app.Quit(2) } catch { Write-Warning 'Could not close the Access probe instance.' }
    }
    $list = $rows = $controls = $form = $forms = $combo = $text = $design = $commands = $db = $app = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    # Restrict cleanup to the generated database and its Jet lock file.
    foreach ($file in @($path, (Join-Path $folder 'probe.ldb'))) {
        if ([IO.File]::Exists($file)) { [IO.File]::Delete($file) }
    }
    [IO.Directory]::Delete($folder, $false)
}
