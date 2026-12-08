[CmdletBinding()]
param([ValidateSet('All','MissingResult','IncorrectResult')][string]$Scenario='All', [string]$ReportPath)
$ErrorActionPreference='Stop'
Import-Module (Join-Path $PSScriptRoot 'ExcelVba.psm1') -Force
if ($ReportPath -and (Test-Path -LiteralPath $ReportPath)) { throw 'Report exists; refusing overwrite.' }
$checks=[Collections.Generic.List[object]]::new()
$errors=[Collections.Generic.List[object]]::new()
$processes=[Collections.Generic.List[object]]::new()
$files=[Collections.Generic.List[string]]::new()
$session=$null; $foreignSession=$null; $unrelatedSession=$null; $lease=$null
$root=Join-Path ([IO.Path]::GetTempPath()) ('CodexVbaSafeguards_'+[guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $root)
$sourcePath=Join-Path $root 'Source.xlsm'
$workingPath=Join-Path $root 'Working.xlsm'
$wrongPath=Join-Path $root 'Other.xlsm'
$alias=Join-Path $root 'SourceAlias.xlsm'
$junction=Join-Path $root 'DirectoryAlias'
foreach($p in @($sourcePath,$workingPath,($workingPath+'.excel-vba.json'),$wrongPath,$alias)) { [void]$files.Add($p) }
$cleaned=$false
function Check($Name,[bool]$Passed,$Data=$null) {
    [void]$checks.Add([pscustomobject]@{Name=$Name;Passed=$Passed;Data=$Data})
    if(-not $Passed){ throw "Check failed: $Name" }
}
function Reject($Name,[scriptblock]$Action,[string]$Pattern) {
    $caught=$null
    try { & $Action | Out-Null } catch { $caught=$_ }
    Check $Name ($null -ne $caught -and $caught.Exception.Message -match $Pattern) $(if($caught){$caught.Exception.ToString()}else{'No error'})
}
function Open-Registered($S,$Path,[bool]$ReadOnly=$false) {
    $b=$S.App.Workbooks.Open($Path,0,$ReadOnly)
    Register-ExcelVbaWorkbook $S $b
    return [pscustomobject]@{ Workbook = $b }
}
function Fixture($S,$Path) {
    $b=$S.App.Workbooks.Add()
    Register-ExcelVbaWorkbook $S $b
    $sheet=$b.Worksheets.Item(1);$sheet.Name='Result';$sheet.Range('A1').Value2='ORIGINAL'
    Register-ExcelVbaComObject $S $sheet
    $other=$b.Worksheets.Add();$other.Name='Neutral';Register-ExcelVbaComObject $S $other
    $component=$b.VBProject.VBComponents.Add(1);$component.Name='GuardProbe'
    Register-ExcelVbaComObject $S $component
    $component.CodeModule.AddFromString($script:initialCode)
    $b.SaveAs($Path,52)
}
$initialCode=@'
Option Explicit
Public Sub WriteTest()
    ThisWorkbook.Worksheets("Result").Range("A1").Value2 = "INITIAL_PLACEHOLDER"
    ThisWorkbook.Worksheets("Result").Range("B1").Value2 = ThisWorkbook.FullName
End Sub
Public Sub MissingResult()
    ThisWorkbook.Worksheets("Result").Range("B2").Value2 = "MissingResult completed"
End Sub
Public Sub IncorrectResult()
    ThisWorkbook.Worksheets("Result").Range("A1").Value2 = "WRONG"
    ThisWorkbook.Worksheets("Result").Range("B2").Value2 = "IncorrectResult completed"
End Sub
'@
$code=$initialCode.Replace('INITIAL_PLACEHOLDER','VBA test successful')
try {
    # Only newly created disposable fixture files use raw COM before binding a copy.
    $session=New-ExcelVbaSession
    Fixture $session $sourcePath
    Fixture $session $wrongPath
    [void]$processes.Add((Close-ExcelVbaSession $session));$session=$null
    Set-Content -LiteralPath $sourcePath -Stream CodexTest -Value 'stream-sentinel'
    $sourceHash=(Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash
    $wrongHash=(Get-FileHash -LiteralPath $wrongPath -Algorithm SHA256).Hash
    Reject 'IdenticalPathRejected' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $sourcePath } 'EXCEL_VBA_SAME_FILE'
    Reject 'NormalizedPathRejected' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath (Join-Path $root 'unused\..\Source.xlsm') } 'EXCEL_VBA_SAME_FILE'
    Reject 'CaseAliasRejected' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $sourcePath.ToUpperInvariant() } 'EXCEL_VBA_SAME_FILE'
    [void](New-Item -ItemType HardLink -Path $alias -Target $sourcePath)
    Reject 'HardLinkAliasRejected' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $alias } 'EXCEL_VBA_SAME_FILE'
    [void](New-Item -ItemType Junction -Path $junction -Target $root)
    Reject 'JunctionAliasRejected' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath (Join-Path $junction 'Source.xlsm') } 'EXCEL_VBA_SAME_FILE'
    $lease=New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $workingPath
    Check 'CopyCreatedByteIdentical' ((Get-FileHash -LiteralPath $workingPath -Algorithm SHA256).Hash -ceq $sourceHash) @{Source=$sourcePath;Working=$workingPath}
    Check 'WorkingCopyNamedStreamPreserved' ((Get-Content -LiteralPath $workingPath -Stream CodexTest -Raw).Trim() -ceq 'stream-sentinel')
    $beforeCopyHash=(Get-FileHash -LiteralPath $workingPath -Algorithm SHA256).Hash
    Reject 'ExistingWorkingCopyNotOverwritten' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $workingPath } 'EXCEL_VBA_WORK_EXISTS'
    Check 'ExistingCopyBytesPreserved' ((Get-FileHash -LiteralPath $workingPath -Algorithm SHA256).Hash -ceq $beforeCopyHash)
    Reject 'SourceOSWriteLock' { $s=[IO.File]::Open($sourcePath,[IO.FileMode]::Open,[IO.FileAccess]::Write,[IO.FileShare]::ReadWrite);$s.Dispose() } 'being used|sharing|another process'
    $session=New-ExcelVbaSession
    $book=(Open-Registered $session $workingPath).Workbook
    $sourceBook=(Open-Registered $session $sourcePath $true).Workbook
    $wrong=(Open-Registered $session $wrongPath).Workbook
    $result=$book.Worksheets.Item('Result');Register-ExcelVbaComObject $session $result
    $neutral=$book.Worksheets.Item('Neutral');Register-ExcelVbaComObject $session $neutral
    $sourceSheet=$sourceBook.Worksheets.Item('Result');Register-ExcelVbaComObject $session $sourceSheet
    $wrongSheet=$wrong.Worksheets.Item('Result');Register-ExcelVbaComObject $session $wrongSheet
    $component=$book.VBProject.VBComponents.Item('GuardProbe');Register-ExcelVbaComObject $session $component
    $wrongComponent=$wrong.VBProject.VBComponents.Item('GuardProbe');Register-ExcelVbaComObject $session $wrongComponent
    Reject 'DirectSourceCellModificationRejected' { Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $sourceBook -Worksheet $sourceSheet -ExpectedWorksheetName Result -Address A1 -Value BAD } 'EXCEL_VBA_SOURCE_TARGET'
    Reject 'DirectSourceModuleModificationRejected' { Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $sourceBook -Component $sourceBook.VBProject.VBComponents.Item('GuardProbe') -ExpectedModuleName GuardProbe -Source $code } 'EXCEL_VBA_SOURCE_TARGET'
    Reject 'WrongWorkbookSameProcessCellRejected' { Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $wrong -Worksheet $wrongSheet -ExpectedWorksheetName Result -Address A1 -Value BAD } 'EXCEL_VBA_UNEXPECTED_WORKBOOK'
    Reject 'WrongWorkbookSameProcessModuleRejected' { Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $wrong -Component $wrongComponent -ExpectedModuleName GuardProbe -Source $code } 'EXCEL_VBA_UNEXPECTED_WORKBOOK'
    Reject 'WrongWorksheetNameRejected' { Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $book -Worksheet $neutral -ExpectedWorksheetName Result -Address A1 -Value BAD } 'EXCEL_VBA_UNEXPECTED_WORKSHEET'
    Reject 'WrongWorksheetOwnerRejected' { Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $book -Worksheet $wrongSheet -ExpectedWorksheetName Result -Address A1 -Value BAD } 'EXCEL_VBA_UNEXPECTED_WORKSHEET'
    Reject 'WrongModuleOwnerRejected' { Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $book -Component $wrongComponent -ExpectedModuleName GuardProbe -Source $code } 'EXCEL_VBA_UNEXPECTED_MODULE'
    Reject 'WrongModuleNameRejected' { Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $book -Component $component -ExpectedModuleName AnotherModule -Source $code } 'EXCEL_VBA_UNEXPECTED_MODULE'
    Check 'RejectedWritesLeftTargetsUnchanged' ($sourceSheet.Range('A1').Value2 -ceq 'ORIGINAL' -and $wrongSheet.Range('A1').Value2 -ceq 'ORIGINAL' -and $component.CodeModule.Lines(1,$component.CodeModule.CountOfLines).Contains('INITIAL_PLACEHOLDER') -and $wrongComponent.CodeModule.Lines(1,$wrongComponent.CodeModule.CountOfLines).Contains('INITIAL_PLACEHOLDER'))
    Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $book -Component $component -ExpectedModuleName GuardProbe -Source $code
    Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $book -Component $component -ExpectedModuleName GuardProbe -Source $initialCode
    Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $book -Component $component -ExpectedModuleName GuardProbe -Source $code
    Check 'RepeatedGuardedModuleEditsSucceeded' ($component.CodeModule.Lines(1,$component.CodeModule.CountOfLines).Contains('VBA test successful'))
    Check 'GuardedModuleModificationSucceeded' ($component.CodeModule.Lines(1,$component.CodeModule.CountOfLines).Contains('VBA test successful'))
    $extra=(New-ExcelVbaModule -Session $session -WorkingCopy $lease -Workbook $book -ModuleName ExtraProbe -Source "Public Sub ExtraTest()`r`nEnd Sub").Component
    Check 'GuardedModuleCreationSucceeded' ($extra.Name -eq 'ExtraProbe')
    Reject 'ExistingModuleNotSilentlyReplaced' { New-ExcelVbaModule -Session $session -WorkingCopy $lease -Workbook $book -ModuleName ExtraProbe -Source "Public Sub Different()`r`nEnd Sub" } 'EXCEL_VBA_MODULE_EXISTS'
    Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $book -Worksheet $result -ExpectedWorksheetName Result -Address A2 -Value 'WORKING_CHANGE'
    Check 'GuardedCellModificationSucceeded' ($result.Range('A2').Value2 -ceq 'WORKING_CHANGE')
    $assertions=@(@{Name='Target output and workbook path';Test={param($target,$returnValue) $target.Worksheets.Item('Result').Range('A1').Value2 -ceq 'VBA test successful' -and $target.Worksheets.Item('Result').Range('B1').Value2 -eq $workingPath}.GetNewClosure()})
    $invoke=@{Session=$session;WorkingCopy=$lease;TargetWorkbook=$book;ContextWorkbook=$book;ContextWorksheet=$result;ExpectedContextWorksheetName='Result';ModuleName='GuardProbe';ProcedureName='WriteTest';Assertions=$assertions}
    if($Scenario -ne 'All') {
        Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $book -Worksheet $result -ExpectedWorksheetName Result -Address A1 -Value ''
        $invoke.ProcedureName=$Scenario
        [void](Invoke-ExcelVbaMacro @invoke)
        throw 'Negative scenario unexpectedly validated.'
    }
    $run=Invoke-ExcelVbaMacro @invoke
    Check 'CorrectContextAndResultsValidated' ($run.Status -ceq 'Validated' -and @($run.Assertions).Count -eq 1)
    $noAssertions=$invoke.Clone();$noAssertions.Assertions=@()
    Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $book -Worksheet $result -ExpectedWorksheetName Result -Address A1 -Value ''
    Reject 'AssertionsRequiredBeforeExecution' { Invoke-ExcelVbaMacro @noAssertions } 'EXCEL_VBA_ASSERTIONS_REQUIRED'
    Check 'MissingAssertionsDidNotExecute' ([string]$result.Range('A1').Value2 -ceq '') @{ActualA1=$result.Range('A1').Value2}
    $wrongInvoke=$invoke.Clone();$wrongInvoke.TargetWorkbook=$wrong
    Reject 'WrongMacroTargetSameProcessRejected' { Invoke-ExcelVbaMacro @wrongInvoke } 'EXCEL_VBA_UNEXPECTED_WORKBOOK'
    $wrongInvoke=$invoke.Clone();$wrongInvoke.ContextWorksheet=$neutral
    Reject 'WrongExecutionSheetRejected' { Invoke-ExcelVbaMacro @wrongInvoke } 'EXCEL_VBA_UNEXPECTED_WORKSHEET'
    foreach($procedure in @('MissingResult','IncorrectResult')) {
        Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $book -Worksheet $result -ExpectedWorksheetName Result -Address A1 -Value ''
        $negative=$invoke.Clone();$negative.ProcedureName=$procedure
        Reject ($procedure+'ValidationFailed') { Invoke-ExcelVbaMacro @negative } 'EXCEL_VBA_VALIDATION_FAILED'
        Check ($procedure+'MacroActuallyCompleted') ($result.Range('B2').Value2 -ceq ($procedure+' completed'))
    }
    $badAssertion=$invoke.Clone();$badAssertion.Assertions=@(@{Name='Missing assertion result';Test={param($b,$v)}})
    Reject 'EmptyAssertionOutputRejected' { Invoke-ExcelVbaMacro @badAssertion } 'EXCEL_VBA_VALIDATION_FAILED'
    $badAssertion.Assertions=@(@{Name='Non Boolean assertion result';Test={param($b,$v) 'true'}})
    Reject 'NonBooleanAssertionRejected' { Invoke-ExcelVbaMacro @badAssertion } 'EXCEL_VBA_VALIDATION_FAILED'
    $badAssertion.Assertions=@(@{Name='Throwing assertion';Test={param($b,$v) throw 'Assertion intentionally failed'}})
    Reject 'AssertionExceptionReportedAsFailure' { Invoke-ExcelVbaMacro @badAssertion } 'EXCEL_VBA_VALIDATION_FAILED'

    $foreignSession=New-ExcelVbaSession
    $foreignBook=(Open-Registered $foreignSession $workingPath $true).Workbook
    $foreignSheet=$foreignBook.Worksheets.Item('Result');Register-ExcelVbaComObject $foreignSession $foreignSheet
    $foreignComponent=$foreignBook.VBProject.VBComponents.Item('GuardProbe');Register-ExcelVbaComObject $foreignSession $foreignComponent
    Reject 'ReadOnlyWorkingCopyRejected' { Set-ExcelVbaCell -Session $foreignSession -WorkingCopy $lease -Workbook $foreignBook -Worksheet $foreignSheet -ExpectedWorksheetName Result -Address A1 -Value BAD } 'EXCEL_VBA_READ_ONLY'
    Reject 'ForeignWorkbookProcessRejected' { Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $foreignBook -Worksheet $foreignSheet -ExpectedWorksheetName Result -Address A1 -Value BAD } 'owned Excel instance'
    Reject 'SameFileForeignWorksheetRejected' { Set-ExcelVbaCell -Session $session -WorkingCopy $lease -Workbook $book -Worksheet $foreignSheet -ExpectedWorksheetName Result -Address A1 -Value BAD } 'owned Excel instance'
    Reject 'SameFileForeignModuleRejected' { Set-ExcelVbaModuleSource -Session $session -WorkingCopy $lease -Workbook $book -Component $foreignComponent -ExpectedModuleName GuardProbe -Source $code } 'EXCEL_VBA_UNEXPECTED_MODULE'
    [void]$processes.Add((Close-ExcelVbaSession $foreignSession));$foreignSession=$null

    # The unrelated fixture is never passed to a mutation or target-session cleanup.
    $unrelatedSession=New-ExcelVbaSession
    $unrelated=$unrelatedSession.App.Workbooks.Add();Register-ExcelVbaWorkbook $unrelatedSession $unrelated
    $unrelated.Worksheets.Item(1).Range('A1').Value2='UNRELATED_SENTINEL'
    Save-ExcelVbaWorkingCopy -Session $session -WorkingCopy $lease -Workbook $book
    [void]$processes.Add((Close-ExcelVbaSession $session));$session=$null
    Check 'WorkingFileChangedButSourceUnchanged' ((Get-FileHash -LiteralPath $workingPath -Algorithm SHA256).Hash -cne $sourceHash -and (Assert-ExcelVbaSourceUnchanged $lease).Unchanged)
    Check 'UnrelatedExcelSurvivedTargetCleanup' ($null -ne (Get-Process -Id $unrelatedSession.ProcessId -ErrorAction SilentlyContinue) -and $unrelated.Worksheets.Item(1).Range('A1').Value2 -ceq 'UNRELATED_SENTINEL')
    [void](Close-ExcelVbaWorkingCopy $lease)
    Reject 'ClosedProtectionLeaseRejected' { Assert-ExcelVbaSourceUnchanged $lease } 'EXCEL_VBA_WORKING_COPY_CLOSED'
    $lease=$null
    Check 'OriginalBytesPreservedAfterDevelopment' ((Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash -ceq $sourceHash)
    Check 'OriginalNamedStreamUnchanged' ((Get-Content -LiteralPath $sourcePath -Stream CodexTest -Raw).Trim() -ceq 'stream-sentinel')
    Check 'OtherWorkbookFilePreserved' ((Get-FileHash -LiteralPath $wrongPath -Algorithm SHA256).Hash -ceq $wrongHash)
    Reject 'ResumeRequiresReview' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $workingPath -Resume } 'EXCEL_VBA_REVIEW_REQUIRED'
    Reject 'StaleReviewedHashRejected' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $workingPath -Resume -ReviewedExistingWork -ExpectedWorkingSHA256 $beforeCopyHash } 'EXCEL_VBA_REVIEW_STALE'
    $reviewedHash=(Get-FileHash -LiteralPath $workingPath -Algorithm SHA256).Hash
    Reject 'ModifiedWorkingCopyNotOverwritten' { New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $workingPath } 'EXCEL_VBA_WORK_EXISTS'
    Check 'ModifiedWorkingCopyBytesPreserved' ((Get-FileHash -LiteralPath $workingPath -Algorithm SHA256).Hash -ceq $reviewedHash)
    $lease=New-ExcelVbaWorkingCopy -SourcePath $sourcePath -WorkingPath $workingPath -Resume -ReviewedExistingWork -ExpectedWorkingSHA256 $reviewedHash
    Check 'ReviewedWorkingCopyResumedWithoutOverwrite' ($lease.Resumed -and (Get-FileHash -LiteralPath $workingPath -Algorithm SHA256).Hash -ceq $reviewedHash)
    $session=New-ExcelVbaSession
    $book=(Open-Registered $session $workingPath).Workbook
    $result=$book.Worksheets.Item('Result');Register-ExcelVbaComObject $session $result
    Check 'WorkingChangesPreservedAfterColdReopen' ($result.Range('A2').Value2 -ceq 'WORKING_CHANGE' -and $book.VBProject.VBComponents.Item('GuardProbe').CodeModule.Lines(1,12).Contains('VBA test successful'))
    $invoke.Session=$session;$invoke.WorkingCopy=$lease;$invoke.TargetWorkbook=$book;$invoke.ContextWorkbook=$book;$invoke.ContextWorksheet=$result
    [void](Invoke-ExcelVbaMacro @invoke)
    Check 'ResumedWorkingCopyExecutedAndValidated' $true
} catch {
    [void]$errors.Add(@{Message=$_.Exception.ToString();Position=$_.InvocationInfo.PositionMessage})
} finally {
    foreach($s in @($foreignSession,$session,$unrelatedSession)) {
        if($null -ne $s -and -not $s.Closed) { try{[void]$processes.Add((Close-ExcelVbaSession $s))}catch{[void]$errors.Add(@{Stage='ExcelCleanup';Message=$_.Exception.ToString()})} }
    }
    if($null -ne $lease -and -not $lease.Closed) { try{[void](Close-ExcelVbaWorkingCopy $lease)}catch{[void]$errors.Add(@{Stage='SourceVerification';Message=$_.Exception.ToString()})} }
    try {
        if(Test-Path -LiteralPath $junction){ Remove-Item -LiteralPath $junction -Force }
        foreach($p in $files){if(Test-Path -LiteralPath $p){Remove-Item -LiteralPath $p}}
        if([IO.Path]::GetFileName([IO.Path]::GetFullPath($root)) -notmatch '^CodexVbaSafeguards_[a-f0-9]{32}$'){throw 'Unexpected cleanup root'}
        if(@(Get-ChildItem -LiteralPath $root -Force).Count -gt 0){throw 'Unexpected test resources remain'}
        Remove-Item -LiteralPath $root
        $cleaned=-not(Test-Path -LiteralPath $root)
    } catch {[void]$errors.Add(@{Stage='FileCleanup';Path=$root;Message=$_.Exception.ToString()})}
}
$report=[ordered]@{Scenario=$Scenario;UTC=[DateTime]::UtcNow.ToString('o');Success=($errors.Count -eq 0);Checks=@($checks.ToArray());Errors=@($errors.ToArray());Processes=@($processes.ToArray());TemporaryRoot=$root;CleanupComplete=$cleaned;ApprovalProvenance='Record tool request outcome separately; historical grants are not observable'}
$json=$report|ConvertTo-Json -Depth 12
if($ReportPath){$json|Set-Content -LiteralPath $ReportPath -Encoding utf8}
Write-Output $json
if($report.Success){exit 0}else{exit 1}

