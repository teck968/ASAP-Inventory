[CmdletBinding()]
param(
    [string]$SourcePath=(Join-Path (Split-Path $PSScriptRoot -Parent) 'assets\workbooks\Inventory-dev.xlsm'),
    [string]$ExpectedSourceSHA256='',
    [ValidateSet('Focused','Final')][string]$Phase='Focused',
    [string[]]$Case=@(),
    [string[]]$Suite=@(),
    [switch]$List,
    [string]$RetryOf='',
    [string]$DiagnosticChange=''
)
$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
$catalog=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'cases.json') -Raw|ConvertFrom-Json
foreach($name in $Case){if($name -notin $catalog.Cases.Name){throw "Unknown case: $name"}}
foreach($name in $Suite){if($name -notin $catalog.Cases.Suite){throw "Unknown suite: $name"}}
$selected=@($catalog.Cases|Where-Object {($Case.Count -eq 0 -or $_.Name -in $Case) -and ($Suite.Count -eq 0 -or $_.Suite -in $Suite)})
if($selected.Count -eq 0){throw 'No test cases selected.'}
if($List){$selected|Select-Object Suite,Name;return}
$retryAttempt=0
if($RetryOf){
    if(-not $DiagnosticChange.Trim()){throw 'A targeted retry must record what changed in the diagnostic approach.'}
    $priorRun=Get-Content -LiteralPath (Resolve-Path -LiteralPath $RetryOf).Path -Raw|ConvertFrom-Json
    if($priorRun.Success){throw 'RetryOf must reference a failed run; use a normal run for new verification.'}
    $retryAttempt=if($priorRun.PSObject.Properties['RetryAttempt']){[int]$priorRun.RetryAttempt+1}else{1}
}
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'tools\excel-vba\ExcelVba.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'scripts\VbaTestSource.psm1') -Force
$source=(Resolve-Path -LiteralPath $SourcePath).Path
$runRoot=Join-Path $PSScriptRoot ('.test-runs\'+[DateTime]::UtcNow.ToString('yyyyMMdd-HHmmss')+'-'+[guid]::NewGuid().ToString('N').Substring(0,8))
[void][IO.Directory]::CreateDirectory($runRoot)
$working=Join-Path $runRoot 'Inventory-dev.xlsm'
$copy=$null;$session=$null;$stage='Source protection'
$report=[ordered]@{
    Success=$false;Phase=$Phase;StartedUTC=[DateTime]::UtcNow.ToString('o');CompletedUTC=$null;DurationSeconds=$null
    SourcePath=$source;TargetPath=$working;AcceptedSourceSHA256=$null;SavedWorkingSHA256=$null
    SelectedCases=@($selected.Name);Results=@();FailureCategory=$null;Error=$null;Exits=@()
    ProductionCodeInstalled=$false;SavePerformed=$false;FreshProcessVerified=$false;TestChangesSaved=$false
    SourceUnchanged=$false;WorkingFileUnchanged=$false;OriginalHistoryPreserved=$false;RetryOf=$RetryOf;RetryAttempt=$retryAttempt;DiagnosticChange=$DiagnosticChange
}
$timer=[Diagnostics.Stopwatch]::StartNew()
function Get-ComponentSource($component){$code=$component.CodeModule;if($code.CountOfLines -eq 0){return ''};$code.Lines(1,$code.CountOfLines).Replace("`r`n","`n").Trim()}
try{
    $copy=New-ExcelVbaWorkingCopy -SourcePath $source -WorkingPath $working
    $report.AcceptedSourceSHA256=$copy.SourceSHA256
    $report.SavedWorkingSHA256=(Get-FileHash -LiteralPath $working).Hash
    if($ExpectedSourceSHA256 -and $copy.SourceSHA256 -cne $ExpectedSourceSHA256){throw 'Source differs from the reviewed fingerprint.'}
    $stage='Excel automation'
    $session=New-ExcelVbaSession
    $session.App.EnableEvents=$false
    $book=$session.App.Workbooks.Open($working,0,$false);Register-ExcelVbaWorkbook $session $book
    $production=@{}
    foreach($component in $book.VBProject.VBComponents){$production[$component.Name]=@{Type=[int]$component.Type;Source=(Get-ComponentSource $component)}}
    if($Phase -eq 'Final'){
        # The runner never installs production code. It verifies the already
        # saved source in a fresh process instead of saving it again unchanged.
        $report.Exits+=Close-ExcelVbaSession $session
        $session=New-ExcelVbaSession
        $session.App.EnableEvents=$false
        $book=$session.App.Workbooks.Open($working,0,$false);Register-ExcelVbaWorkbook $session $book
        if($book.VBProject.VBComponents.Count -ne $production.Count){throw 'Saved production component count changed.'}
        foreach($component in $book.VBProject.VBComponents){
            if([int]$component.Type -ne $production[$component.Name].Type -or (Get-ComponentSource $component) -cne $production[$component.Name].Source){throw ('Saved source/type differs: '+$component.Name)}
        }
        $report.FreshProcessVerified=$true
    }
    $stage='Test setup'
    $sources=@{}
    $modules=@($catalog.SupportModules)+@($selected.Module|Select-Object -Unique)
    foreach($name in $modules){
        if($production.ContainsKey($name)){throw ('Test module conflicts with production component: '+$name)}
        $sources[$name]=Get-Content -LiteralPath (Join-Path $PSScriptRoot ('vba\'+$name+'.bas')) -Raw
    }
    $prepared=Get-PreparedTestSources -Sources $sources -ExistingSources @($production.Values|ForEach-Object Source)
    foreach($name in $modules){
        [void](New-ExcelVbaModule -Session $session -WorkingCopy $copy -Workbook $book -ModuleName $name -Source $prepared[$name])
    }
    Assert-ExcelVbaEditTarget -Session $session -WorkingCopy $copy -Workbook $book
    [void]$book.Names.Add('_ASAP_TEST_RUN',('="ASAP-TEST:'+([guid]::NewGuid().ToString('N'))+'"'))
    $assets=$book.Worksheets.Item('Assets');Register-ExcelVbaComObject $session $assets
    $log=$book.Worksheets.Item('Change Log');Register-ExcelVbaComObject $session $log
    $historyRows=$log.Cells.Item($log.Rows.Count,1).End(-4162).Row
    $history=$log.Range('A1:L'+$historyRows).Formula2
    $sourceSheetCount=$book.Worksheets.Count
    foreach($testCase in $selected){
        $stage='Case execution'
        $caseResult=[ordered]@{Name=$testCase.Name;Suite=$testCase.Suite;Passed=$false;Checks=0;DurationSeconds=$null;FailureCategory=$null;Error=$null}
        $caseTimer=[Diagnostics.Stopwatch]::StartNew()
        $resultPath=Join-Path $runRoot ($testCase.Name+'.txt')
        $assertions=@(
            @{Name=($testCase.Name+': behavior assertions');Test={param($target,$returned)
                [IO.File]::WriteAllText($resultPath,[string]$returned)
                $match=[regex]::Match([string]$returned,'\APASSED=(\d+)\nCASE=([^\n]+)\n')
                if(-not $match.Success){return $false}
                $caseResult.Checks=[int]$match.Groups[1].Value
                return $caseResult.Checks -gt 0 -and $match.Groups[2].Value -ceq $testCase.Name
            }.GetNewClosure()},
            @{Name=($testCase.Name+': test target and sheets retained');Test={param($target,$returned)
                return $target.FullName -ieq $working -and $target.Worksheets.Count -eq $sourceSheetCount -and [string]$target.Names.Item('_ASAP_TEST_RUN').RefersTo -like '*ASAP-TEST:*'
            }.GetNewClosure()}
        )
        try{
            $result=Invoke-ExcelVbaMacro -Session $session -WorkingCopy $copy -TargetWorkbook $book -ContextWorkbook $book -ContextWorksheet $assets -ExpectedContextWorksheetName 'Assets' -ModuleName $testCase.Module -ProcedureName $testCase.Procedure -Arguments @($testCase.Name) -Assertions $assertions
            $caseResult.Passed=$result.Status -eq 'Validated'
        }catch{
            $caseResult.Error=$_.Exception.Message
            $caseResult.FailureCategory='Unclassified case failure'
            throw
        }finally{
            $caseResult.DurationSeconds=[Math]::Round($caseTimer.Elapsed.TotalSeconds,2)
            $report.Results+=,[pscustomobject]$caseResult
        }
    }
    $stage='Preservation'
    $now=$log.Range('A1:L'+$historyRows).Formula2
    for($r=1;$r -le $historyRows;$r++){for($c=1;$c -le 12;$c++){if([string]$now[$r,$c] -cne [string]$history[$r,$c]){throw 'Preexisting history entries changed during testing.'}}}
    $report.OriginalHistoryPreserved=$true
    $report.Success=$true
}catch{
    $report.Error=$_.Exception.Message
    $report.FailureCategory=if($stage -eq 'Case execution'){'Unclassified case failure'}else{$stage}
    # A failing check requires diagnosis before it is called a product defect.
    # There are no automatic retries or automatic full-suite reruns.
    if($null -ne $session -and -not $session.Closed -and $stage -eq 'Test setup'){
        foreach($name in $modules){try{[IO.File]::WriteAllText((Join-Path $runRoot ($name+'-observed.txt')),(Get-ComponentSource $book.VBProject.VBComponents.Item($name)))}catch{}}
    }
}finally{
    try{if($null -ne $session -and -not $session.Closed){$session.App.EnableEvents=$false;$report.Exits+=Close-ExcelVbaSession $session}}catch{$report.Success=$false;$report.Error=[string]$report.Error+' | '+$_.Exception.Message;$report.FailureCategory='Cleanup'}
    try{if($null -ne $copy -and -not $copy.Closed){[void](Close-ExcelVbaWorkingCopy $copy);$report.SourceUnchanged=$true}}catch{$report.Success=$false;$report.Error=[string]$report.Error+' | '+$_.Exception.Message;$report.FailureCategory='Source protection'}
    if(Test-Path -LiteralPath $working){$report.WorkingFileUnchanged=(Get-FileHash -LiteralPath $working).Hash -ceq $report.SavedWorkingSHA256;if(-not $report.WorkingFileUnchanged){$report.Success=$false;$report.Error=[string]$report.Error+' | Saved test copy changed.'}}
    $report.CompletedUTC=[DateTime]::UtcNow.ToString('o');$report.DurationSeconds=[Math]::Round($timer.Elapsed.TotalSeconds,2)
    $report|ConvertTo-Json -Depth 7|Set-Content -LiteralPath (Join-Path $runRoot 'report.json')
}
$checkTotal=0;foreach($caseResult in $report.Results){$checkTotal+=$caseResult.Checks}
[pscustomobject]@{Success=$report.Success;Phase=$Phase;SelectedCases=$report.SelectedCases;PassedCases=@($report.Results|Where-Object Passed).Count;Checks=$checkTotal;DurationSeconds=$report.DurationSeconds;FailureCategory=$report.FailureCategory;Error=$report.Error;Report=(Join-Path $runRoot 'report.json')}|ConvertTo-Json -Depth 4
if(-not $report.Success){exit 1}
