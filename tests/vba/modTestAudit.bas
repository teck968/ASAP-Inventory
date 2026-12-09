Option Explicit

Public Function RunCase(ByVal caseName As String) As String
    Dim t As ListObject, sh As Worksheet, asset As Range, original As Variant, initialRowCount As Long, last As Long
    Dim before As Long, i As Long, plan As Object, outcome As Object, originalProtection As Boolean, savedProtection As Variant
    Dim report As Worksheet
    On Error GoTo Failed
    TestBegin caseName
    Set sh = ThisWorkbook.Worksheets("Assets")
    Select Case caseName
    Case "RollbackReused"
        CheckRollback True
    Case "RollbackAppended"
        CheckRollback False
    Case "RollbackFirstRow"
        CheckRollback False, True
    Case Else
        Err.Raise vbObjectError + 2932, , "Unknown test case: " & caseName
    End Select
    RunCase = TestResult()
    Exit Function
Failed:
    RunCase = TestFailure(Err.Description)
End Function

Private Sub CheckRollback(ByVal reuse As Boolean, Optional ByVal initiallyEmpty As Boolean = False)
    Dim t As ListObject, sh As Worksheet, log As Worksheet, asset As Range, fixtureRowCount As Long, before As Long
    Dim plan As Object, outcome As Object, title As String, c As Long
    If initiallyEmpty Then
        TestFixture 0, False, True
    ElseIf reuse Then
        TestFixture 2, True, True
    Else
        TestFixture 1, True, True
    End If
    title = IIf(initiallyEmpty, "First row", IIf(reuse, "Reused row", "Appended row"))
    Set t = TestAssetsTable(): Set sh = ThisWorkbook.Worksheets("Assets")
    Set log = ThisWorkbook.Worksheets("Change Log")
    If reuse Then
        Set asset = t.ListRows(2).Range
        asset.NumberFormat = "0.00": asset.Font.Name = "Arial": asset.Font.Size = 14
        asset.HorizontalAlignment = xlRight: asset.VerticalAlignment = xlBottom
    End If
    fixtureRowCount = t.ListRows.Count: before = LogLastRow()
    log.Unprotect Password:=AuditPassword
    log.Protect Password:=AuditPassword, UserInterfaceOnly:=False
    Set plan = PrepareScan("Add Units", "_APPEND_ROLLBACK", TestAssetType, TestLocation, False)
    Set outcome = CommitScan(plan, False)
    TestExpect title & ": failed log write rejects add", Not outcome("Success")
    TestExpect title & ": rollback keeps table size and log", t.ListRows.Count = fixtureRowCount And LogLastRow() = before
    If initiallyEmpty Then
        TestExpect "First-row failure leaves empty inventory", t.DataBodyRange Is Nothing And Len(SafeText(sh.Range("A2").Value2)) = 0
    Else
        TestExpect title & ": rollback preserves existing record", sh.Range("A2").Value2 = "_APPEND_SEED" And sh.Range("B2").Value2 = TestAssetType
    End If
    If reuse Then
        For c = 1 To 5
            TestExpect "Rollback restores empty contents column " & c, Len(SafeText(asset.Cells(1, c).Formula2)) = 0
            TestExpect "Rollback restores formats column " & c, asset.Cells(1, c).NumberFormat = "0.00" And asset.Cells(1, c).Font.Name = "Arial" And asset.Cells(1, c).Font.Size = 14 And asset.Cells(1, c).HorizontalAlignment = xlRight And asset.Cells(1, c).VerticalAlignment = xlBottom
        Next c
    Else
        TestExpect "Rollback removes only the newly appended record", Len(SafeText(sh.Range("A3").Value2)) = 0
    End If
    TestExpect title & ": failure restores events and protection", Application.EnableEvents And Not InventoryBusy And sh.ProtectContents And log.ProtectContents
    InitializeInventory
End Sub

