Option Explicit

Public Function RunCase(ByVal caseName As String) As String
    Dim t As ListObject, sh As Worksheet, asset As Range, original As Variant, initialRowCount As Long, last As Long
    Dim before As Long, i As Long, plan As Object, outcome As Object, originalProtection As Boolean, savedProtection As Variant
    Dim report As Worksheet, capacities As Object
    On Error GoTo Failed
    TestBegin caseName
    Set sh = ThisWorkbook.Worksheets("Assets")
    Select Case caseName
    Case "CurrentData"
        Set t = TestAssetsTable()
        originalProtection = sh.ProtectContents
        initialRowCount = t.ListRows.Count
        If initialRowCount > 0 Then original = t.DataBodyRange.Formula2
        before = LogLastRow()
        Set asset = TestAddedUnit("_APPEND_CURRENT_A")
        last = asset.Row
        TestCheckRecord asset, "_APPEND_CURRENT_A"
        TestCheckAddLog before, "_APPEND_CURRENT_A", asset.Row
        If initialRowCount > 0 Then TestExpect "All preexisting occupied rows retain values and formulas", TestMatchesOriginal(original, initialRowCount)
        TestExpect "Original protection state retained", sh.ProtectContents = originalProtection
        Set asset = TestAddedUnit("_APPEND_CURRENT_B")
        TestExpect "Consecutive adds occupy adjacent rows", asset.Row = last + 1
        TestCheckRecord asset, "_APPEND_CURRENT_B"
        If initialRowCount > 0 Then TestExpect "Preexisting records still unchanged after consecutive adds", TestMatchesOriginal(original, initialRowCount)
    Case "TrailingRows"
        TestFixture 4
            Set t = TestAssetsTable()
            For i = 1 To 3
                Set asset = TestAddedUnit("_APPEND_MULTI_" & i)
                TestExpect "Multiple trailing blanks filled in order " & i, asset.Row = i + 2 And t.ListRows.Count = 4
            Next i
            Set asset = TestAddedUnit("_APPEND_MULTI_4")
            TestExpect "Extends after all trailing slots are filled", asset.Row = 6 And t.ListRows.Count = 5
    Case "InteriorGap"
        TestFixture 4
            sh.Range("A4:F4").Value2 = Array("_LATER_SEED", "_LATER_SEED", TestAssetType, 1, TestLocation, "Stock In")
            InitializeInventory
            Set asset = TestAddedUnit("_APPEND_INTERIOR")
            TestExpect "Interior gap retained; add follows the last record", asset.Row = 5 And Len(SafeText(sh.Range("A3").Value2)) = 0 And sh.Range("A4").Value2 = "_LATER_SEED"
    Case "PartialRow"
        TestFixture 3
            sh.Range("C4").Value2 = "Keep partial record"
            InitializeInventory
            Set asset = TestAddedUnit("_APPEND_PARTIAL")
            TestExpect "Missing serial does not allow partial row overwrite", asset.Row = 5 And sh.Range("C4").Value2 = "Keep partial record" And Len(SafeText(sh.Range("A3").Value2)) = 0
    Case "FormulaRow"
        TestFixture 3
            sh.Range("B4").NumberFormat = "General"
            sh.Range("B4").Formula2 = "=" & Chr$(34) & Chr$(34)
            InitializeInventory
            Set asset = TestAddedUnit("_APPEND_FORMULA")
            TestExpect "Formula returning empty text is preserved", asset.Row = 5 And sh.Range("B4").HasFormula And sh.Range("B4").Formula2 = "=" & Chr$(34) & Chr$(34)
    Case "ZeroRow"
        TestFixture 3
            sh.Range("D4").Value2 = 0
            InitializeInventory
            Set asset = TestAddedUnit("_APPEND_ZERO")
            TestExpect "Zero is content and is not overwritten", asset.Row = 5 And sh.Range("D4").Value2 = 0
    Case "ErrorRow"
        TestFixture 3
            sh.Range("C4").Value2 = CVErr(xlErrNA)
            InitializeInventory
            Set asset = TestAddedUnit("_APPEND_ERROR")
            TestExpect "Error value is content and is not overwritten", asset.Row = 5 And IsError(sh.Range("C4").Value2)
    Case "EmptyInventory"
        TestFixture 3, False
            Set asset = TestAddedUnit("00000123456789")
            TestExpect "Completely empty inventory reuses first table row", asset.Row = 2 And TestAssetsTable().ListRows.Count = 3
            TestCheckRecord asset, "00000123456789"
            TestExpect "Leading zeros remain literal text", VarType(asset.Cells(1, 1).Value2) = vbString
    Case "HeaderOnly"
        TestFixture 0, False
            TestExpect "Zero-row fixture has no data body", TestAssetsTable().DataBodyRange Is Nothing
            sh.Range("A3").Value2 = "_OUTSIDE_TABLE"
            InitializeInventory
            Set asset = TestAddedUnit("_APPEND_EMPTY")
            TestExpect "Header-only inventory writes one record immediately below headers", asset.Row = 2 And TestAssetsTable().ListRows.Count = 1 And Application.CountIf(TestAssetsTable().ListColumns(1).DataBodyRange, "_APPEND_EMPTY") = 1
            TestExpect "First add preserves content immediately below empty table", sh.Range("A3").Value2 = "_OUTSIDE_TABLE"
            TestCheckRecord asset, "_APPEND_EMPTY"
            Set asset = TestAddedUnit("_APPEND_EMPTY_NEXT")
            TestExpect "Second header-only scan follows first without a gap", asset.Row = 3
            TestExpect "Normal expansion shifts existing content below the table", sh.Range("A4").Value2 = "_OUTSIDE_TABLE"
            TestCheckRecord asset, "_APPEND_EMPTY_NEXT"
            sh.Range("A4").ClearContents
    Case "Filtered"
        TestFixture 4
            sh.Range("A3:F3").Value2 = Array("_HIDDEN_SEED", "_HIDDEN_SEED", TestAssetType, 1, TestLocation, "Stock In")
            TestAssetsTable().Range.AutoFilter field:=1, Criteria1:="_APPEND_SEED"
            InitializeInventory
            Set asset = TestAddedUnit("_APPEND_FILTERED")
            TestExpect "Filtered table uses physical last record", asset.Row = 4 And sh.Range("A3").Value2 = "_HIDDEN_SEED" And TestAssetsTable().AutoFilter.Filters(1).On
    Case "AutomaticBins"
        TestFixture 2
            Set capacities = InventoryTypes()
            Set asset = TestAddedUnit("_APPEND_AUTOBIN", True)
            TestExpect "Automatic bin allocation works with a reused row", asset.Row = 3 And asset.Cells(1, 4).Value2 = IIf(CDbl(capacities(TestAssetType)) = 1, 2, 1) And TestAssetsTable().ListRows.Count = 2
    Case "Duplicate"
        TestFixture 2
            Set asset = TestAddedUnit("_APPEND_AUTOBIN", True)
            before = LogLastRow(): initialRowCount = TestAssetsTable().ListRows.Count
            Set plan = PrepareScan("Add Units", "_APPEND_AUTOBIN", TestAssetType, TestLocation, False)
            Set outcome = CommitScan(plan, False)
            TestExpect "Duplicate rejection changes neither records nor history", Not outcome("Success") And TestAssetsTable().ListRows.Count = initialRowCount And LogLastRow() = before
    Case Else
        Err.Raise vbObjectError + 2932, , "Unknown test case: " & caseName
    End Select
    RunCase = TestResult()
    Exit Function
Failed:
    RunCase = TestFailure(Err.Description)
End Function
