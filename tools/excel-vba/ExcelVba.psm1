Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'WorkbookProtection.ps1')

function Register-ExcelVbaComObject {
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$Object)
    if ($Session.Closed) { throw 'Excel session is closed.' }
    if (-not [Runtime.InteropServices.Marshal]::IsComObject($Object)) { throw 'Expected a COM object.' }
    [void]$Session.References.Add($Object)
}
function Assert-ExcelVbaOwnership {
    param([Parameter(Mandatory)]$Session)
    if ($Session.Closed) { throw 'Excel session is closed.' }
    $process = Get-Process -Id $Session.ProcessId -ErrorAction Stop
    try {
        if ($process.ProcessName -ine 'EXCEL' -or $process.StartTime.ToUniversalTime().Ticks -ne $Session.StartTicks) {
            throw 'Excel process identity changed; refusing automation.'
        }
    } finally { $process.Dispose() }
}
function Assert-ExcelVbaWorkbook {
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$Workbook)
    Assert-ExcelVbaOwnership $Session
    $currentWindow = [long]$Workbook.Application.Hwnd
    [uint32]$currentProcessId = 0
    [void][CodexExcelVba.Native]::GetWindowThreadProcessId([IntPtr]$currentWindow, [ref]$currentProcessId)
    if ([int]$currentProcessId -ne $Session.ProcessId) { throw 'Workbook is not in the owned Excel instance.' }
    if ($Session.ObservedWindowHandles -notcontains $currentWindow) { $Session.ObservedWindowHandles += $currentWindow }
}
function Register-ExcelVbaWorkbook {
    param([Parameter(Mandatory)]$Session, [Parameter(Mandatory)]$Workbook)
    Assert-ExcelVbaWorkbook $Session $Workbook
    foreach ($known in $Session.Workbooks) {
        if ([object]::ReferenceEquals($known, $Workbook)) { throw 'Workbook already registered.' }
    }
    [void]$Session.Workbooks.Add($Workbook)
    Register-ExcelVbaComObject $Session $Workbook
}
function New-ExcelVbaSession {
    [CmdletBinding()]
    param()
    if (-not ('CodexExcelVba.Native' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
namespace CodexExcelVba {
    public static class Native {
        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    }
}
'@
    }
    $existing = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $app = $null
    $owned = $false
    try {
        $app = New-Object -ComObject Excel.Application
        [uint32]$excelProcessId = 0
        $hwnd = [long]$app.Hwnd
        [void][CodexExcelVba.Native]::GetWindowThreadProcessId([IntPtr]$hwnd, [ref]$excelProcessId)
        if ($excelProcessId -eq 0 -or $existing -contains [int]$excelProcessId) {
            throw 'Could not establish a separate new Excel process.'
        }
        $owned = $true
        $process = Get-Process -Id $excelProcessId -ErrorAction Stop
        try { $startTicks = $process.StartTime.ToUniversalTime().Ticks } finally { $process.Dispose() }
        if ($app.Workbooks.Count -ne 0) { throw 'Unexpected preloaded workbook; refusing workbook operations.' }
        $app.Visible = $false
        $app.DisplayAlerts = $false
        return [pscustomobject]@{
            App = $app; ProcessId = [int]$excelProcessId; StartTicks = $startTicks
            WindowHandle = $hwnd; ObservedWindowHandles = @($hwnd); Version = [string]$app.Version; Build = [string]$app.Build
            AutomationSecurity = [int]$app.AutomationSecurity; Closed = $false; ExitVerified = $false
            References = [Collections.Generic.List[object]]::new()
            Workbooks = [Collections.Generic.List[object]]::new()
            ContextRecoveries = 0
        }
    } catch {
        $failure = $_
        if ($null -ne $app) {
            if ($owned) { try { $app.Quit() } catch { Write-Warning ('Excel initialization cleanup: ' + $_.Exception.Message) } }
            try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch { }
        }
        throw $failure
    }
}
function Get-ExcelVbaNamingConflict {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$TargetWorkbook, [Parameter(Mandatory)]$ContextWorkbook)
    $conflicts = [Collections.Generic.List[string]]::new()
    $sheets = $ContextWorkbook.Sheets
    try {
        for ($index = 1; $index -le $sheets.Count; $index++) {
            $sheet = $sheets.Item($index)
            if ([string]::Equals([string]$sheet.Name, [string]$TargetWorkbook.Name, [StringComparison]::OrdinalIgnoreCase)) {
                [void]$conflicts.Add([string]$sheet.Name)
            }
            $sheet = $null
        }
    } finally { $sheets = $null }
    return $conflicts.ToArray()
}
function Test-ExcelVbaContext {
    param($Session, $Workbook, $Worksheet)
    $activeBook = $Session.App.ActiveWorkbook
    $activeSheet = $Session.App.ActiveSheet
    if ($null -eq $activeBook -or $null -eq $activeSheet) { return $false }
    return (
        [string]::Equals([string]$activeBook.FullName, [string]$Workbook.FullName, [StringComparison]::OrdinalIgnoreCase) -and
        [string]::Equals([string]$activeSheet.Name, [string]$Worksheet.Name, [StringComparison]::OrdinalIgnoreCase) -and
        [string]::Equals([string]$activeSheet.Parent.FullName, [string]$Workbook.FullName, [StringComparison]::OrdinalIgnoreCase)
    )
}
function Set-ExcelVbaContext {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Session,
        [Parameter(Mandatory)]$Workbook,
        [Parameter(Mandatory)]$Worksheet,
        [string]$AnchorAddress = 'A1'
    )
    Assert-ExcelVbaWorkbook $Session $Workbook
    Assert-ExcelVbaWorkbook $Session $Worksheet.Parent
    if (-not [string]::Equals([string]$Worksheet.Parent.FullName, [string]$Workbook.FullName, [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Context sheet does not belong to the supplied workbook.'
    }
    [void]$Workbook.Activate()
    [void]$Worksheet.Activate()
    if (-not (Test-ExcelVbaContext $Session $Workbook $Worksheet)) {
        $anchor = $Worksheet.Range($AnchorAddress)
        try { [void]$Session.App.Goto($anchor, $false) } finally { $anchor = $null }
        $Session.ContextRecoveries++
        if (-not (Test-ExcelVbaContext $Session $Workbook $Worksheet)) {
            throw 'EXCEL_VBA_CONTEXT_MISMATCH: active workbook, sheet, or parent differs after Goto.'
        }
    }
    [pscustomobject]@{ Workbook = [string]$Session.App.ActiveWorkbook.FullName; Worksheet = [string]$Session.App.ActiveSheet.Name }
}
function Invoke-ExcelVbaMacro {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Session,
        [Parameter(Mandatory)]$TargetWorkbook,
        [Parameter(Mandatory)]$WorkingCopy,
        [Parameter(Mandatory)]$ContextWorkbook,
        [Parameter(Mandatory)]$ContextWorksheet,
        [Parameter(Mandatory)][string]$ExpectedContextWorksheetName,
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z][A-Za-z0-9_]*$')][string]$ProcedureName,
        [ValidatePattern('^[A-Za-z][A-Za-z0-9_]*$')][string]$ModuleName,
        [object[]]$Arguments = @(),
        [string]$AnchorAddress = 'A1',
        [object[]]$Assertions = @()
    )
    if ($Arguments.Count -gt 3) { throw 'Helper supports at most three positional macro arguments.' }
    Assert-ExcelVbaAssertionSpec $Assertions
    Assert-ExcelVbaEditTarget $Session $WorkingCopy $TargetWorkbook
    if (-not [string]::Equals([string]$ContextWorksheet.Name, $ExpectedContextWorksheetName, [StringComparison]::OrdinalIgnoreCase)) { throw 'EXCEL_VBA_UNEXPECTED_WORKSHEET: execution context name differs.' }
    $context = Set-ExcelVbaContext -Session $Session -Workbook $ContextWorkbook -Worksheet $ContextWorksheet -AnchorAddress $AnchorAddress
    $conflicts = @(Get-ExcelVbaNamingConflict -TargetWorkbook $TargetWorkbook -ContextWorkbook $ContextWorkbook)
    if ($conflicts.Count -gt 0) {
        throw ('EXCEL_VBA_NAME_COLLISION: context workbook contains a sheet named ' + $TargetWorkbook.Name + '. Choose an owned conflict-free workbook; do not silently rename user sheets.')
    }
    $entryPoint = if ($ModuleName) { $ModuleName + '.' + $ProcedureName } else { $ProcedureName }
    $call = "'" + ([string]$TargetWorkbook.Name).Replace("'", "''") + "'!" + $entryPoint
    try {
    switch ($Arguments.Count) {
        0 { $result = $Session.App.Run($call) }
        1 { $result = $Session.App.Run($call, $Arguments[0]) }
        2 { $result = $Session.App.Run($call, $Arguments[0], $Arguments[1]) }
        3 { $result = $Session.App.Run($call, $Arguments[0], $Arguments[1], $Arguments[2]) }
    }
    $verified = @(Test-ExcelVbaAssertions -Assertions $Assertions -Workbook $TargetWorkbook -ReturnValue $result)
    Assert-ExcelVbaEditTarget $Session $WorkingCopy $TargetWorkbook
    [pscustomobject]@{ Status = 'Validated'; Call = $call; TargetWorkbook = [string]$TargetWorkbook.FullName; Context = $context; ReturnValue = $result; Assertions = $verified }
    } finally { [void](Assert-ExcelVbaSourceUnchanged $WorkingCopy) }
}
function Close-ExcelVbaSession {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Session)
    if ($Session.Closed) {
        if (-not $Session.ExitVerified) { throw ('Excel references were released but exit was not verified: PID=' + $Session.ProcessId + ', StartTicks=' + $Session.StartTicks) }
        return [pscustomobject]@{ ProcessId = $Session.ProcessId; AlreadyClosed = $true; NormalExit = $true }
    }
    Assert-ExcelVbaOwnership $Session
    $errors = [Collections.Generic.List[string]]::new()
    foreach ($workbook in $Session.Workbooks) {
        try { $workbook.Close($false) } catch { [void]$errors.Add('Workbook close: ' + $_.Exception.Message) }
    }
    $Session.Workbooks.Clear()
    try { $Session.App.Quit() } catch { [void]$errors.Add('Excel Quit: ' + $_.Exception.Message) }
    for ($index = $Session.References.Count - 1; $index -ge 0; $index--) {
        $reference = $Session.References[$index]
        try {
            if ([Runtime.InteropServices.Marshal]::IsComObject($reference)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($reference) }
        } catch { [void]$errors.Add('COM release: ' + $_.Exception.Message) }
    }
    $Session.References.Clear()
    try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Session.App) } catch { [void]$errors.Add('Application release: ' + $_.Exception.Message) }
    $Session.App = $null
    $Session.Closed = $true
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    $process = Get-Process -Id $Session.ProcessId -ErrorAction SilentlyContinue
    $exited = $true
    if ($null -ne $process) {
        try {
            if ($process.StartTime.ToUniversalTime().Ticks -eq $Session.StartTicks) { $exited = $process.WaitForExit(5000) }
        } finally { $process.Dispose() }
    }
    $Session.ExitVerified = $exited
    if (-not $exited) { [void]$errors.Add('Owned Excel remains running: PID=' + $Session.ProcessId + ', StartTicks=' + $Session.StartTicks) }
    if ($errors.Count -gt 0) { throw ($errors -join ' | ') }
    [pscustomobject]@{ ProcessId = $Session.ProcessId; StartTicks = $Session.StartTicks; NormalExit = $exited; ContextRecoveries = $Session.ContextRecoveries; ObservedWindowHandles = @($Session.ObservedWindowHandles) }
}
Export-ModuleMember -Function New-ExcelVbaSession, Register-ExcelVbaWorkbook, Register-ExcelVbaComObject, Get-ExcelVbaNamingConflict, Set-ExcelVbaContext, Invoke-ExcelVbaMacro, Close-ExcelVbaSession
Export-ModuleMember -Function New-ExcelVbaWorkingCopy, Close-ExcelVbaWorkingCopy, Assert-ExcelVbaSourceUnchanged, Assert-ExcelVbaEditTarget, New-ExcelVbaModule, Set-ExcelVbaModuleSource, Set-ExcelVbaCell, Save-ExcelVbaWorkingCopy


