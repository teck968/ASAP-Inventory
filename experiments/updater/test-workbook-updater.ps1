$ErrorActionPreference='Stop'
Set-StrictMode -Version Latest
$projectRoot=Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
Import-Module (Join-Path $projectRoot 'tools\excel-vba\ExcelVba.psm1') -Force
$evidenceRoot=Join-Path $projectRoot '.inventory-dev-work\updater-prototype'
[void][IO.Directory]::CreateDirectory($evidenceRoot)
$acceptedHash='F2C795EB50113E9428F496AEDF870B245D3908897CD2C85FA318DCD25BF24388'
$runRoot=Join-Path $evidenceRoot ('run-'+[guid]::NewGuid().ToString('N'))
$sourceRoot=Join-Path $runRoot 'source';$targetRoot=Join-Path $runRoot 'target';$controllerRoot=Join-Path $runRoot 'controller';$packageRoot=Join-Path $runRoot 'package'
foreach($directory in @($sourceRoot,$targetRoot,$controllerRoot,$packageRoot)){[void][IO.Directory]::CreateDirectory($directory)}
$targetSource=Join-Path $sourceRoot 'Inventory-v1.0.0.xlsm';$targetPath=Join-Path $targetRoot 'Inventory-dev.xlsm'
$controllerSource=Join-Path $sourceRoot 'Updater.xlsm';$controllerPath=Join-Path $controllerRoot 'Updater-dev.xlsm'
$targetCopy=$null;$controllerCopy=$null;$session=$null;$server=$null
$report=[ordered]@{Success=$false;RunRoot=$runRoot;AcceptedSourceSHA256=$acceptedHash;SecuritySettingsChanged=$false;Checks=@();Exits=@();MacroResults=@();PackageFiles=@();Error=$null;UTC=[DateTime]::UtcNow.ToString('o')}
function Check([string]$Name,[bool]$Passed){$script:report.Checks+=@{Name=$Name;Passed=$Passed};if(-not $Passed){throw "Failed: $Name"}}
function ComponentSource($Workbook,[string]$Name){$component=$Workbook.VBProject.VBComponents.Item($Name);Register-ExcelVbaComObject $session $component;$code=$component.CodeModule;Register-ExcelVbaComObject $session $code;return $code.Lines(1,$code.CountOfLines)}
function AssertSecondaryDestination(){Assert-ExcelVbaEditTarget -Session $session -WorkingCopy $targetCopy -Workbook $targetBook;if($targetBook.FullName -ine $targetPath -or $targetBook.Name -cne 'Inventory-dev.xlsm'){throw 'Unexpected secondary update target.'}}
function SharedHash([string]$Path){$stream=[IO.File]::Open($Path,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::ReadWrite);$sha=[Security.Cryptography.SHA256]::Create();try{return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','')}finally{$sha.Dispose();$stream.Dispose()}}
try{
    # The live release may remain open. Use only the archived, byte-identical
    # accepted release as the immutable source for these isolated test copies.
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive=[IO.Compression.ZipFile]::OpenRead((Join-Path $projectRoot 'assets\releases\Inventory-v1.0.0.zip'))
    try{$entry=@($archive.Entries|Where-Object FullName -eq 'Inventory-v1.0.0.xlsm');if($entry.Count -ne 1){throw 'Accepted release archive entry is ambiguous.'};[IO.Compression.ZipFileExtensions]::ExtractToFile($entry[0],$targetSource,$false)}finally{$archive.Dispose()}
    Check 'Archived source exactly matches the approved release' ((Get-FileHash -LiteralPath $targetSource).Hash -ceq $acceptedHash)

    # Create only a new, empty disposable fixture with raw COM. All edits to
    # existing workbooks below use separately bound, source-protected copies.
    $session=New-ExcelVbaSession
    $session.App.EnableEvents=$false
    $fixture=$session.App.Workbooks.Add();Register-ExcelVbaWorkbook $session $fixture
    $fixture.Worksheets.Item(1).Name='Updater'
    $fixture.Worksheets.Item('Updater').Range('A1').Value2='Workbook-hosted updater feasibility test'
    $fixture.SaveAs($controllerSource,52)
    $report.Exits+=Close-ExcelVbaSession $session
    $session=$null
    $targetCopy=New-ExcelVbaWorkingCopy -SourcePath $targetSource -WorkingPath $targetPath
    $controllerCopy=New-ExcelVbaWorkingCopy -SourcePath $controllerSource -WorkingPath $controllerPath
    Check 'Two separate protected working-copy bindings active' (-not $targetCopy.Closed -and -not $controllerCopy.Closed)

    $session=New-ExcelVbaSession
    $session.App.EnableEvents=$false
    $targetBook=$session.App.Workbooks.Open($targetPath,0,$false);Register-ExcelVbaWorkbook $session $targetBook
    $controllerBook=$session.App.Workbooks.Open($controllerPath,0,$false);Register-ExcelVbaWorkbook $session $controllerBook
    AssertSecondaryDestination
    $baselineSetup=ComponentSource $targetBook 'modInventorySetup'
    $baselineSheet=ComponentSource $targetBook 'Sheet1'
    $baselineForm=ComponentSource $targetBook 'frmInventory'
    $report.AssetRowsBefore=$targetBook.Worksheets.Item('Assets').ListObjects.Item('Assets').ListRows.Count
    $report.LogLastRowBefore=$targetBook.Worksheets.Item('Change Log').Cells.Item(1048576,1).End(-4162).Row

    foreach($item in @(@{Name='modInventorySetup';File='modInventorySetup.bas'},@{Name='frmInventory';File='frmInventory.frm'})){
        AssertSecondaryDestination
        $component=$targetBook.VBProject.VBComponents.Item($item.Name);Register-ExcelVbaComObject $session $component
        if($component.Name -cne $item.Name){throw 'Wrong export component.'}
        $component.Export((Join-Path $packageRoot $item.File))
    }
    $formExportPath=Join-Path $packageRoot 'frmInventory.frm'
    $formExport=[IO.File]::ReadAllText($formExportPath,[Text.Encoding]::GetEncoding(1252))
    if(-not $formExport.Contains('Private Sub UserForm_Initialize()')){throw 'Unexpected native form initialization code.'}
    $formExport=$formExport.Replace('Private Sub UserForm_Initialize()',('Private Sub UserForm_Initialize()'+"`r`n"+'    Me.Caption = "ASAP Inventory - updater probe"'))
    [IO.File]::WriteAllText($formExportPath,$formExport,[Text.Encoding]::GetEncoding(1252))
    $marker=@'

Public Function WorkbookUpdaterProbeStatus() As String
    Load frmInventory
    WorkbookUpdaterProbeStatus = "module-probe|" & Sheet1.UpdateProbeMarker() & "|" & frmInventory.Caption & "|pages=" & frmInventory.tabs.Pages.Count
    Unload frmInventory
End Function
'@
    [IO.File]::AppendAllText((Join-Path $packageRoot 'modInventorySetup.bas'),$marker,[Text.Encoding]::GetEncoding(1252))
    $sheetMarker=@'

Public Function UpdateProbeMarker() As String
    UpdateProbeMarker = "document-probe"
End Function
'@
    [IO.File]::WriteAllText((Join-Path $packageRoot 'Sheet1-code.txt'),$baselineSheet+$sheetMarker,[Text.Encoding]::GetEncoding(1252))
    $packageFiles=@(Get-ChildItem -LiteralPath $packageRoot -File)
    Check 'Native form export includes its binary designer resources' ((Test-Path -LiteralPath (Join-Path $packageRoot 'frmInventory.frx')) -and $packageFiles.Count -eq 4)
    Check 'Update feed contains zero Excel documents' (@($packageFiles|Where-Object Extension -match '^\.xl').Count -eq 0)
    $report.PackageFiles=@($packageFiles|ForEach-Object {@{Name=$_.Name;SHA256=(Get-FileHash -LiteralPath $_.FullName).Hash;Bytes=$_.Length}})

    $controllerSourceText=Get-Content -LiteralPath (Join-Path $PSScriptRoot 'modUpdaterProbe.bas') -Raw
    [void](New-ExcelVbaModule -Session $session -WorkingCopy $controllerCopy -Workbook $controllerBook -ModuleName 'modUpdaterProbe' -Source $controllerSourceText)
    Save-ExcelVbaWorkingCopy -Session $session -WorkingCopy $controllerCopy -Workbook $controllerBook
    $report.ControllerSHA256Before=SharedHash $controllerPath

    $listener=[Net.Sockets.TcpListener]::new([Net.IPAddress]::Loopback,0);$listener.Start();$port=$listener.LocalEndpoint.Port;$listener.Stop()
    $python=(Get-Command python).Source
    $server=Start-Process -FilePath $python -ArgumentList @('-u','-m','http.server',"$port",'--bind','127.0.0.1','--directory',('"'+$packageRoot+'"')) -WindowStyle Hidden -PassThru -RedirectStandardOutput (Join-Path $runRoot 'server-output.txt') -RedirectStandardError (Join-Path $runRoot 'server-errors.txt')
    $serverStart=$server.StartTime.ToUniversalTime().Ticks
    $baseUrl="http://127.0.0.1:$port"
    $ready=$false
    for($attempt=0;$attempt -lt 10;$attempt++){try{[void](Invoke-WebRequest -Uri ($baseUrl+'/modInventorySetup.bas') -UseBasicParsing -TimeoutSec 2);$ready=$true;break}catch{Start-Sleep -Milliseconds 200}}
    Check 'Private loopback source-only update feed reachable' $ready
    $controllerSheet=$controllerBook.Worksheets.Item('Updater');Register-ExcelVbaComObject $session $controllerSheet

    $negative=@(@{Name='Updater refuses to modify its own running project';Test={param($target,$returned) [string]$returned -like 'REJECTED|Updater must not modify its own running project.*' -and $target.VBProject.VBComponents.Item('modUpdaterProbe').Type -eq 1}})
    AssertSecondaryDestination
    $result=Invoke-ExcelVbaMacro -Session $session -WorkingCopy $controllerCopy -TargetWorkbook $controllerBook -ContextWorkbook $controllerBook -ContextWorksheet $controllerSheet -ExpectedContextWorksheetName 'Updater' -ModuleName 'modUpdaterProbe' -ProcedureName 'ApplyWorkbookUpgrade' -Arguments @($controllerPath,$baseUrl,(Join-Path $controllerRoot 'wrong-target')) -Assertions $negative
    $report.MacroResults+=@{Case='Reject controller as destination';Return=$result.ReturnValue;Status=$result.Status}

    $missing=@(@{Name='Missing package rejected before code edits';Test={param($target,$returned) $a=$targetBook.VBProject.VBComponents.Item('modInventorySetup').CodeModule;$b=$targetBook.VBProject.VBComponents.Item('Sheet1').CodeModule;$c=$targetBook.VBProject.VBComponents.Item('frmInventory').CodeModule; [string]$returned -like 'REJECTED|Download rejected: HTTP 404*' -and $a.Lines(1,$a.CountOfLines) -ceq $baselineSetup -and $b.Lines(1,$b.CountOfLines) -ceq $baselineSheet -and $c.Lines(1,$c.CountOfLines) -ceq $baselineForm}.GetNewClosure()})
    AssertSecondaryDestination
    $result=Invoke-ExcelVbaMacro -Session $session -WorkingCopy $controllerCopy -TargetWorkbook $controllerBook -ContextWorkbook $controllerBook -ContextWorksheet $controllerSheet -ExpectedContextWorksheetName 'Updater' -ModuleName 'modUpdaterProbe' -ProcedureName 'ApplyWorkbookUpgrade' -Arguments @($targetPath,($baseUrl+'/missing'),(Join-Path $controllerRoot 'missing-package')) -Assertions $missing
    $report.MacroResults+=@{Case='Reject missing package without changing target';Return=$result.ReturnValue;Status=$result.Status}

    $expectedModule=(Get-Content -LiteralPath (Join-Path $packageRoot 'modInventorySetup.bas') -Raw)
    $applyAssertions=@(
        @{Name='Updater runs inside controller workbook and updates separate development project';Test={param($target,$returned) [string]$returned -ceq 'APPLIED|host=Updater-dev.xlsm|target=Inventory-dev.xlsm|module=1|document=1|form=1' -and $target.FullName -ceq $controllerPath -and $targetBook.FullName -ceq $targetPath}.GetNewClosure()},
        @{Name='Module and bound worksheet code installed';Test={param($target,$returned) $a=$targetBook.VBProject.VBComponents.Item('modInventorySetup').CodeModule;$b=$targetBook.VBProject.VBComponents.Item('Sheet1').CodeModule; $a.Lines(1,$a.CountOfLines).Contains('Public Function WorkbookUpdaterProbeStatus()') -and $b.Lines(1,$b.CountOfLines).Contains('UpdateProbeMarker = "document-probe"')}.GetNewClosure()},
        @{Name='Native form designer and five pages restored';Test={param($target,$returned) $form=$targetBook.VBProject.VBComponents.Item('frmInventory');$code=$form.CodeModule;$form.Type -eq 3 -and $code.Lines(1,$code.CountOfLines).Contains('Me.Caption = "ASAP Inventory - updater probe"') -and $form.Designer.Controls.Item('tabs').Pages.Count -eq 5}.GetNewClosure()}
    )
    AssertSecondaryDestination
    $downloaded=Join-Path $controllerRoot 'downloaded-package'
    $result=Invoke-ExcelVbaMacro -Session $session -WorkingCopy $controllerCopy -TargetWorkbook $controllerBook -ContextWorkbook $controllerBook -ContextWorksheet $controllerSheet -ExpectedContextWorksheetName 'Updater' -ModuleName 'modUpdaterProbe' -ProcedureName 'ApplyWorkbookUpgrade' -Arguments @($targetPath,$baseUrl,$downloaded) -Assertions $applyAssertions
    $report.MacroResults+=@{Case='Apply code/document/form package from hosted VBA';Return=$result.ReturnValue;Status=$result.Status}
    foreach($file in $report.PackageFiles){Check ('Downloaded resource matches feed: '+$file.Name) ((Get-FileHash -LiteralPath (Join-Path $downloaded $file.Name)).Hash -ceq $file.SHA256)}
    $targetSheet=$targetBook.Worksheets.Item('Assets');Register-ExcelVbaComObject $session $targetSheet
    $executionEvidence=Join-Path $runRoot 'component-execution.txt'
    $execution=@(@{Name='Imported standard module, worksheet function and form execute together';Test={param($target,$returned) [IO.File]::WriteAllText($executionEvidence,[string]$returned); [string]$returned -ceq 'module-probe|document-probe|ASAP Inventory - updater probe|pages=5' -and $target.Worksheets.Item('Assets').ListObjects.Item('Assets').ListRows.Count -eq $report.AssetRowsBefore}.GetNewClosure()})
    Save-ExcelVbaWorkingCopy -Session $session -WorkingCopy $targetCopy -Workbook $targetBook
    $report.TargetSHA256=SharedHash $targetPath
    $report.TargetPath=$targetPath;$report.SourcePath=$targetSource
    $report.ControllerPath=$controllerPath
    $report.Exits+=Close-ExcelVbaSession $session
    $session=New-ExcelVbaSession
    $session.App.EnableEvents=$false
    $targetBook=$session.App.Workbooks.Open($targetPath,0,$false);Register-ExcelVbaWorkbook $session $targetBook
    $targetSheet=$targetBook.Worksheets.Item('Assets');Register-ExcelVbaComObject $session $targetSheet
    $result=Invoke-ExcelVbaMacro -Session $session -WorkingCopy $targetCopy -TargetWorkbook $targetBook -ContextWorkbook $targetBook -ContextWorksheet $targetSheet -ExpectedContextWorksheetName 'Assets' -ModuleName 'modInventorySetup' -ProcedureName 'WorkbookUpdaterProbeStatus' -Assertions $execution
    $report.MacroResults+=@{Case='Execute installed components after saving and restart';Return=$result.ReturnValue;Status=$result.Status}
    Check 'Saved upgraded components execute after fresh Excel restart' ($result.Status -eq 'Validated')
    Check 'Asset count unchanged after upgrade and reopening' ($targetBook.Worksheets.Item('Assets').ListObjects.Item('Assets').ListRows.Count -eq $report.AssetRowsBefore)
    Check 'Change history unchanged after upgrade and reopening' ($targetBook.Worksheets.Item('Change Log').Cells.Item(1048576,1).End(-4162).Row -eq $report.LogLastRowBefore)
    Check 'Controller file unchanged by hosted upgrade execution' ((SharedHash $controllerPath) -ceq $report.ControllerSHA256Before)
    $report.Success=$true
}catch{
    $report.Error=$_.Exception.ToString()+"`n"+$_.ScriptStackTrace
}finally{
    try{if($null -ne $session -and -not $session.Closed){$report.Exits+=Close-ExcelVbaSession $session}}catch{$report.Success=$false;$report.Error=[string]$report.Error+"`nExcel cleanup: "+$_.Exception.Message}
    foreach($binding in @($controllerCopy,$targetCopy)){try{if($null -ne $binding -and -not $binding.Closed){[void](Close-ExcelVbaWorkingCopy $binding)}}catch{$report.Success=$false;$report.Error=[string]$report.Error+"`nSource verification: "+$_.Exception.Message}}
    if($null -ne $server){try{if(-not $server.HasExited){if($server.StartTime.ToUniversalTime().Ticks -ne $serverStart){throw 'Server process identity changed.'};Stop-Process -Id $server.Id -ErrorAction Stop;$server.WaitForExit(5000)}}catch{$report.Success=$false;$report.Error=[string]$report.Error+"`nFeed cleanup: "+$_.Exception.Message};$server.Dispose()}
    $report|ConvertTo-Json -Depth 10|Set-Content -LiteralPath (Join-Path $runRoot 'report.json')
    $report|ConvertTo-Json -Depth 10|Set-Content -LiteralPath (Join-Path $evidenceRoot 'latest-report.json')
}
$report|ConvertTo-Json -Depth 10
if(-not $report.Success){exit 1}
