$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
$projectRoot=Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
Import-Module (Join-Path $projectRoot 'tools\excel-vba\ExcelVba.psm1') -Force
$evidenceRoot=Join-Path $projectRoot '.inventory-dev-work\updater-prototype'
$prior=Get-Content -LiteralPath (Join-Path $evidenceRoot 'latest-report.json') -Raw|ConvertFrom-Json
if(-not $prior.Success){throw 'Workbook-hosted prototype must pass first.'}
$source=Join-Path $prior.RunRoot 'source\Updater.xlsm'
$working=$prior.ControllerPath
$copy=$null;$session=$null
$report=[ordered]@{Success=$false;AuthenticationUsed=$false;SecuritySettingsChanged=$false;Result=$null;Exits=@();Error=$null;UTC=[DateTime]::UtcNow.ToString('o')}
try{
    $reviewed=(Get-FileHash -LiteralPath $working).Hash
    $copy=New-ExcelVbaWorkingCopy -SourcePath $source -WorkingPath $working -Resume -ReviewedExistingWork -ExpectedWorkingSHA256 $reviewed
    $session=New-ExcelVbaSession
    $session.App.EnableEvents=$false
    $book=$session.App.Workbooks.Open($working,0,$false);Register-ExcelVbaWorkbook $session $book
    [void](New-ExcelVbaModule -Session $session -WorkingCopy $copy -Workbook $book -ModuleName 'modPublicTransportProbe' -Source (Get-Content -LiteralPath (Join-Path $PSScriptRoot 'modPublicTransportProbe.bas') -Raw))
    $sheet=$book.Worksheets.Item('Updater');Register-ExcelVbaComObject $session $sheet
    $assertions=@(@{Name='Workbook VBA reads public GitHub release metadata and source without credentials';Test={param($target,$returned) $report.Result=[string]$returned; [string]$returned -ceq 'public-release-api=200|public-source=200|authentication=none' -and $target.Worksheets.Item('Updater').Range('A1').Value2 -ceq 'Workbook-hosted updater feasibility test'}.GetNewClosure()})
    $result=Invoke-ExcelVbaMacro -Session $session -WorkingCopy $copy -TargetWorkbook $book -ContextWorkbook $book -ContextWorksheet $sheet -ExpectedContextWorksheetName 'Updater' -ModuleName 'modPublicTransportProbe' -ProcedureName 'ProbePublicGitHubAccess' -Assertions $assertions
    $report.Result=$result.ReturnValue
    $report.Success=($result.Status -eq 'Validated')
}catch{$report.Error=$_.Exception.ToString()+"`n"+$_.ScriptStackTrace}finally{
    try{if($null -ne $session -and -not $session.Closed){$report.Exits+=Close-ExcelVbaSession $session}}catch{$report.Success=$false;$report.Error=[string]$report.Error+"`n"+$_.Exception.Message}
    try{if($null -ne $copy -and -not $copy.Closed){[void](Close-ExcelVbaWorkingCopy $copy)}}catch{$report.Success=$false;$report.Error=[string]$report.Error+"`n"+$_.Exception.Message}
    $report|ConvertTo-Json -Depth 5|Set-Content -LiteralPath (Join-Path $evidenceRoot 'public-transport-report.json')
}
$report|ConvertTo-Json -Depth 5
if(-not $report.Success){exit 1}
