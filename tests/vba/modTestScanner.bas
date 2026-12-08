Option Explicit

Public Function RunCase(ByVal caseName As String) As String
    Dim t As ListObject, sh As Worksheet, asset As Range, original As Variant, initialRowCount As Long, last As Long
    Dim before As Long, i As Long, plan As Object, outcome As Object, originalProtection As Boolean, savedProtection As Variant
    Dim report As Worksheet
    On Error GoTo Failed
    TestBegin caseName
    Set sh = ThisWorkbook.Worksheets("Assets")
    Select Case caseName
    Case "ScannerAppend"
        TestFixture 2
            Load frmInventory
            frmInventory.tabs.Value = 1
            frmInventory.cboAddType.Value = TestAssetType: frmInventory.cboAddLocation.Value = TestLocation
            TestExpect "Scanner automatic bins still default off", Not frmInventory.chkAutoBin.Value
            frmInventory.txtAdd.Value = "_APPEND_UI_OK": frmInventory.cmdOK1.Value = True
            TestExpect "Scanner OK reuses trailing empty row", sh.Range("A3").Value2 = "_APPEND_UI_OK" And TestAssetsTable().ListRows.Count = 2 And frmInventory.tabs.Pages(1).Controls("lstResults1").ListCount = 1
            frmInventory.txtAdd.Value = "_APPEND_UI_ENTER": frmInventory.SubmitScan 1
            TestExpect "Scanner shared Enter path appends consecutively", sh.Range("A4").Value2 = "_APPEND_UI_ENTER" And TestAssetsTable().ListRows.Count = 3 And frmInventory.tabs.Pages(1).Controls("lstResults1").ListCount = 2
            TestExpect "Scanner clears input after successful scans", Len(frmInventory.txtAdd.Value) = 0
            Unload frmInventory
            Set report = ThisWorkbook.Worksheets("Reports")
            TestExpect "Pivot totals include all scanned units", report.PivotTables("PivotTable-UnitDescriptionStock").GetPivotData("Count of SERIAL").Value2 = 3
    Case Else
        Err.Raise vbObjectError + 2932, , "Unknown test case: " & caseName
    End Select
    RunCase = TestResult()
    Exit Function
Failed:
    RunCase = TestFailure(Err.Description)
End Function
