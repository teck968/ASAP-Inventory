[CmdletBinding()]
param(
    [ValidateSet('Probe','Smoke')][string]$Mode = 'Smoke',
    [ValidateRange(1,10)][int]$Cycles = 3,
    [string]$ReportPath
)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'ExcelVba.psm1') -Force
if ($ReportPath -and (Test-Path -LiteralPath $ReportPath)) { throw 'Report path already exists; refusing overwrite.' }
$checks = [Collections.Generic.List[object]]::new()
$processes = [Collections.Generic.List[object]]::new()
$errors = [Collections.Generic.List[object]]::new()
$rawObservations = [Collections.Generic.List[object]]::new()
$session = $null
$workingCopy = $null
$sourceBookPath = $null
$testRoot = $null
$bookPath = $null
$directoryRemoved = $true
$environmentInfo = $null
function Get-ErrorDetails($record) {
    $chain = @()
    $exception = $record.Exception
    while ($null -ne $exception) {
        $chain += [ordered]@{ Type = $exception.GetType().FullName; Message = $exception.Message; HResult = ('0x{0:X8}' -f $exception.HResult) }
        $exception = $exception.InnerException
    }
    return $chain
}
function Check($name, [bool]$passed, $data) {
    [void]$checks.Add([pscustomobject]@{ Name = $name; Passed = $passed; Data = $data })
    if (-not $passed) { throw ('Verification failed: ' + $name) }
}
function Verify-Effect($name) {
    $values = [ordered]@{
        A1 = $resultSheet.Range('A1').Value2
        Workbook = $resultSheet.Range('B1').Value2
        Count = $resultSheet.Range('C1').Value2
        DecoyA1 = $decoySheet.Range('A1').Value2
    }
    Check $name ($values.A1 -ceq 'VBA test successful' -and $values.Workbook -eq $bookPath -and $values.Count -eq 1 -and $values.DecoyA1 -ceq 'DECOY_UNCHANGED') $values
}
try {
    $session = New-ExcelVbaSession
    $environmentInfo = [ordered]@{ Version = $session.Version; Build = $session.Build; AutomationSecurityObserved = $session.AutomationSecurity; SecuritySettingsChanged = $false }
    Check 'SeparateExcelStarted' $true @{ PID = $session.ProcessId; StartTicks = $session.StartTicks }
    if ($Mode -eq 'Smoke') {
        $testRoot = Join-Path ([IO.Path]::GetTempPath()) ('CodexExcelVba_' + [guid]::NewGuid().ToString('N'))
        [void](New-Item -ItemType Directory -Path $testRoot)
        $directoryRemoved = $false
        $bookPath = Join-Path $testRoot ('VbaProbe_' + [guid]::NewGuid().ToString('N').Substring(0,8) + '.xlsm')
        $book = $session.App.Workbooks.Add()
        Register-ExcelVbaWorkbook $session $book
        $resultSheet = $book.Worksheets.Item(1)
        Register-ExcelVbaComObject $session $resultSheet
        $resultSheet.Name = 'Result'
        $neutralSheet = $book.Worksheets.Add()
        Register-ExcelVbaComObject $session $neutralSheet
        $neutralSheet.Name = 'Neutral'
        $component = $book.VBProject.VBComponents.Add(1)
        Register-ExcelVbaComObject $session $component
        $component.Name = 'CodexVbaProbe'
        $codeModule = $component.CodeModule
        Register-ExcelVbaComObject $session $codeModule
        $initial = @'
Option Explicit
Public Sub WriteTest()
    ThisWorkbook.Worksheets("Result").Range("A1").Value2 = "INITIAL_PLACEHOLDER"
    ThisWorkbook.Worksheets("Result").Range("B1").Value2 = ThisWorkbook.FullName
    ThisWorkbook.Worksheets("Result").Range("C1").Value2 = ThisWorkbook.Worksheets("Result").Range("C1").Value2 + 1
End Sub
Public Sub ArgumentProbe(ByVal first As String, Optional ByVal second As String = "", Optional ByVal third As String = "")
    ThisWorkbook.Worksheets("Result").Range("D1").Value2 = first & "|" & second & "|" & third
End Sub
'@
        $codeModule.AddFromString($initial)
        $codeModule.ReplaceLine(3, '    ThisWorkbook.Worksheets("Result").Range("A1").Value2 = "VBA test successful"')
        $source = $codeModule.Lines(1, $codeModule.CountOfLines)
        Check 'StandardModuleCreatedAndModified' ([int]$component.Type -eq 1 -and $source.Contains('VBA test successful') -and -not $source.Contains('INITIAL_PLACEHOLDER')) @{ Module = $component.Name; Lines = $codeModule.CountOfLines }
        $book.SaveAs($bookPath, 52)
        Check 'SavedAsXlsm' ([int]$book.FileFormat -eq 52 -and $book.HasVBProject -and (Test-Path -LiteralPath $bookPath)) @{ Bytes = (Get-Item -LiteralPath $bookPath).Length }
        [void]$processes.Add((Close-ExcelVbaSession $session))
        $session = $null
        $sourceBookPath = $bookPath
        $bookPath = Join-Path $testRoot ('Work_' + [guid]::NewGuid().ToString('N').Substring(0,8) + '.xlsm')
        $workingCopy = New-ExcelVbaWorkingCopy -SourcePath $sourceBookPath -WorkingPath $bookPath
        foreach ($cycle in 1..$Cycles) {
            $session = New-ExcelVbaSession
            $book = $session.App.Workbooks.Open($bookPath, 0, $false)
            Register-ExcelVbaWorkbook $session $book
            $resultSheet = $book.Worksheets.Item('Result')
            Register-ExcelVbaComObject $session $resultSheet
            $neutralSheet = $book.Worksheets.Item('Neutral')
            Register-ExcelVbaComObject $session $neutralSheet
            $component = $book.VBProject.VBComponents.Item('CodexVbaProbe')
            Register-ExcelVbaComObject $session $component
            $codeModule = $component.CodeModule
            Register-ExcelVbaComObject $session $codeModule
            Check "Cycle$cycle.SourcePreserved" ([int]$component.Type -eq 1 -and $codeModule.Lines(1, $codeModule.CountOfLines) -ceq $source -and $codeModule.ProcStartLine('WriteTest', 0) -gt 0) @{ PID = $session.ProcessId; A1BeforeExecution = $resultSheet.Range('A1').Value2 }
            $decoy = $session.App.Workbooks.Add()
            Register-ExcelVbaWorkbook $session $decoy
            $decoySheet = $decoy.Worksheets.Item(1)
            Register-ExcelVbaComObject $session $decoySheet
            $decoySheet.Name = 'Neutral'
            $decoyContext = $decoy.Worksheets.Add()
            Register-ExcelVbaComObject $session $decoyContext
            $decoyContext.Name = 'DecoyData'
            $decoySheet.Range('A1').Value2 = 'DECOY_UNCHANGED'
            $assertions = @(@{Name='Expected cells, workbook identity, invocation count, decoy sentinel';Test={param($target,$returnValue) $target.Worksheets.Item('Result').Range('A1').Value2 -ceq 'VBA test successful' -and $target.Worksheets.Item('Result').Range('B1').Value2 -eq $bookPath -and $target.Worksheets.Item('Result').Range('C1').Value2 -eq 1 -and $decoySheet.Range('A1').Value2 -ceq 'DECOY_UNCHANGED'}.GetNewClosure()})

            foreach ($targetCollision in @($false,$true)) {
                foreach ($decoyCollision in @($false,$true)) {
                    $neutralSheet.Name = if ($targetCollision) { $book.Name } else { 'Neutral' }
                    $decoySheet.Name = if ($decoyCollision) { $book.Name } else { 'Neutral' }
                    foreach ($context in @('Target','Decoy')) {
                        $contextBook = $book
                        $contextSheet = $resultSheet
                        $expectedBlocked = $targetCollision
                        if ($context -eq 'Decoy') { $contextBook = $decoy; $contextSheet = $decoyContext; $expectedBlocked = $decoyCollision }
                        foreach ($moduleName in @('', 'CodexVbaProbe')) {
                            $resultSheet.Range('A1:C1').ClearContents()
                            $caught = $null
                            try {
                                $invoke = @{ Session = $session; WorkingCopy = $workingCopy; TargetWorkbook = $book; ContextWorkbook = $contextBook; ContextWorksheet = $contextSheet; ExpectedContextWorksheetName = $contextSheet.Name; ProcedureName = 'WriteTest'; Assertions = $assertions }
                                if ($moduleName) { $invoke.ModuleName = $moduleName }
                                [void](Invoke-ExcelVbaMacro @invoke)
                            } catch { $caught = $_ }
                            $name = "Cycle$cycle.TargetCollision=$targetCollision.DecoyCollision=$decoyCollision.Context=$context.Module=$moduleName"
                            if ($expectedBlocked) {
                                Check ($name + '.GuardRefusedWithoutExecution') ($null -ne $caught -and $caught.Exception.Message.Contains('EXCEL_VBA_NAME_COLLISION') -and $null -eq $resultSheet.Range('A1').Value2 -and $decoySheet.Range('A1').Value2 -ceq 'DECOY_UNCHANGED') @{ Message = $(if ($null -ne $caught) { $caught.Exception.Message } else { $null }) }
                            } else {
                                if ($null -ne $caught) { throw $caught }
                                Verify-Effect ($name + '.CorrectTarget')
                            }
                        }
                    }
                }
            }
            $neutralSheet.Name = 'Neutral'
            $decoySheet.Name = $book.Name
            foreach ($usePath in @($false,$true)) {
                foreach ($moduleName in @('', 'CodexVbaProbe.')) {
                    $resultSheet.Range('A1:C1').ClearContents()
                    [void](Set-ExcelVbaContext -Session $session -Workbook $decoy -Worksheet $decoyContext)
                    $address = if ($usePath) { $bookPath } else { $book.Name }
                    $call = "'" + $address.Replace("'", "''") + "'!" + $moduleName + 'WriteTest'
                    $caught = $null
                    try { [void]$session.App.Run($call) } catch { $caught = $_ }
                    if ($null -eq $caught) {
                        Verify-Effect "Cycle$cycle.RawCollisionNotReproduced"
                        [void]$rawObservations.Add(@{ Cycle = $cycle; Call = $call; Reproduced = $false })
                    } else {
                        $details = @(Get-ErrorDetails $caught)
                        Check "Cycle$cycle.RawCollisionObserved" (@($details | Where-Object HResult -eq '0x800A03EC').Count -gt 0 -and $null -eq $resultSheet.Range('A1').Value2) $details
                        [void]$rawObservations.Add(@{ Cycle = $cycle; Call = $call; Reproduced = $true; Error = $details })
                    }
                }
            }
            $decoySheet.Name = 'Neutral'
            $resultSheet.Range('A1:C1').ClearContents()
            [void](Invoke-ExcelVbaMacro -Session $session -WorkingCopy $workingCopy -TargetWorkbook $book -ContextWorkbook $decoy -ContextWorksheet $decoyContext -ExpectedContextWorksheetName 'DecoyData' -ModuleName 'CodexVbaProbe' -ProcedureName 'WriteTest' -Assertions $assertions)
            Verify-Effect "Cycle$cycle.RenameRecovery"
            foreach ($argumentCount in 1..3) {
                $arguments = @('one','two','three')[0..($argumentCount - 1)]
                $expected = switch ($argumentCount) { 1 { 'one||' } 2 { 'one|two|' } 3 { 'one|two|three' } }
                $argumentAssertions = @(@{Name='Expected argument result';Test={param($target,$returnValue) $target.Worksheets.Item('Result').Range('D1').Value2 -ceq $expected}.GetNewClosure()})
                [void](Invoke-ExcelVbaMacro -Session $session -WorkingCopy $workingCopy -TargetWorkbook $book -ContextWorkbook $book -ContextWorksheet $resultSheet -ExpectedContextWorksheetName 'Result' -ModuleName 'CodexVbaProbe' -ProcedureName 'ArgumentProbe' -Arguments $arguments -Assertions $argumentAssertions)
                Check "Cycle$cycle.Arguments$argumentCount" ($resultSheet.Range('D1').Value2 -ceq $expected) @{ Value = $resultSheet.Range('D1').Value2 }
            }
            $resultSheet.Range('A1:C1').ClearContents()
            $caught = $null
            try { [void](Invoke-ExcelVbaMacro -Session $session -WorkingCopy $workingCopy -TargetWorkbook $book -ContextWorkbook $book -ContextWorksheet $decoyContext -ExpectedContextWorksheetName 'DecoyData' -ProcedureName 'WriteTest' -Assertions $assertions) } catch { $caught = $_ }
            Check "Cycle$cycle.WrongSheetParentRefused" ($null -ne $caught -and $caught.Exception.Message.Contains('does not belong') -and $null -eq $resultSheet.Range('A1').Value2) $null
            [void]$processes.Add((Close-ExcelVbaSession $session))
            $session = $null
        }
    }
} catch {
    [void]$errors.Add(@{ Stage = 'Execution'; Details = @(Get-ErrorDetails $_) })
} finally {
    if ($null -ne $session -and -not $session.Closed) {
        try { [void]$processes.Add((Close-ExcelVbaSession $session)) } catch { [void]$errors.Add(@{ Stage = 'ExcelCleanup'; PID = $session.ProcessId; StartTicks = $session.StartTicks; Details = @(Get-ErrorDetails $_) }) }
    }
    if ($null -ne $testRoot) {
        try {
            if ($null -ne $workingCopy -and -not $workingCopy.Closed) { Check 'OriginalSourcePreserved' (Assert-ExcelVbaSourceUnchanged $workingCopy).Unchanged @{Source=$workingCopy.SourcePath;SHA256=$workingCopy.SourceSHA256}; [void](Close-ExcelVbaWorkingCopy $workingCopy) }
            if ($bookPath -and (Test-Path -LiteralPath $bookPath)) { Remove-Item -LiteralPath $bookPath }
            if ($sourceBookPath -and (Test-Path -LiteralPath $sourceBookPath)) { Remove-Item -LiteralPath $sourceBookPath }
            if ($bookPath -and (Test-Path -LiteralPath ($bookPath + '.excel-vba.json'))) { Remove-Item -LiteralPath ($bookPath + '.excel-vba.json') }
            $resolved = [IO.Path]::GetFullPath($testRoot)
            if ([IO.Path]::GetFileName($resolved) -notmatch '^CodexExcelVba_[a-f0-9]{32}$') { throw 'Unexpected test-directory identity.' }
            if (@(Get-ChildItem -LiteralPath $resolved -Force).Count -ne 0) { throw ('Unexpected files remain in ' + $resolved) }
            Remove-Item -LiteralPath $resolved
            $directoryRemoved = -not (Test-Path -LiteralPath $resolved)
        } catch { [void]$errors.Add(@{ Stage = 'FileCleanup'; Path = $testRoot; Details = @(Get-ErrorDetails $_) }) }
    }
}
$report = [ordered]@{
    Mode = $Mode; UTC = [DateTime]::UtcNow.ToString('o'); Success = ($errors.Count -eq 0)
    Environment = $environmentInfo; RequestedColdCycles = $(if ($Mode -eq 'Smoke') { $Cycles } else { 0 })
    Checks = @($checks.ToArray()); RawCollisionObservations = @($rawObservations.ToArray())
    Processes = @($processes.ToArray()); TemporaryDirectory = $testRoot; TemporaryDirectoryRemoved = $directoryRemoved
    Errors = @($errors.ToArray())
    ApprovalProvenance = 'Not observable from this script; record the execution-tool request and review outcome separately.'
}
$json = $report | ConvertTo-Json -Depth 12
if ($ReportPath) { $json | Set-Content -LiteralPath $ReportPath -Encoding UTF8 }
Write-Output $json
if ($report.Success) { exit 0 } else { exit 1 }

