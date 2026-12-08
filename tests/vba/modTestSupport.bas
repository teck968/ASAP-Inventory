Option Explicit
Private checks As Long
Private evidence As String
Private initialAssetsState As Variant
Private initialReportsProtected As Boolean
Private sessionReady As Boolean
Private expectedAssetsProtected As Boolean
Public TestAssetType As String
Public TestLocation As String

Public Sub TestBegin(ByVal caseName As String)
    Dim marker As String, choices As Object, keys As Variant
    On Error GoTo WrongTarget
    marker = ThisWorkbook.Names("_ASAP_TEST_RUN").RefersTo
    If InStr(1, marker, "ASAP-TEST:", vbBinaryCompare) = 0 Then GoTo WrongTarget
    If InStr(1, ThisWorkbook.FullName, "\.test-runs\", vbTextCompare) = 0 Then GoTo WrongTarget
    On Error GoTo 0
    If Not sessionReady Then
        initialAssetsState = ReadProtection(ThisWorkbook.Worksheets("Assets"))
        initialReportsProtected = ThisWorkbook.Worksheets("Reports").ProtectContents
        sessionReady = True
    End If
    expectedAssetsProtected = ThisWorkbook.Worksheets("Assets").ProtectContents
    checks = 0: evidence = "CASE=" & caseName & vbLf
    Application.EnableEvents = True
    InitializeInventory
    Set choices = InventoryTypes(): keys = choices.Keys: TestAssetType = CStr(keys(0))
    Set choices = InventoryLocations(): keys = choices.Keys: TestLocation = CStr(keys(0))
    Exit Sub
WrongTarget:
    Err.Raise vbObjectError + 2930, , "Tests require a runner-owned disposable workbook."
End Sub

Public Function TestResult() As String
    TestExpect "Events and busy state restored", Application.EnableEvents And Not InventoryBusy
    TestExpect "Reports protection setting retained", ThisWorkbook.Worksheets("Reports").ProtectContents = initialReportsProtected
    TestExpect "Assets protection retained during operation", ThisWorkbook.Worksheets("Assets").ProtectContents = expectedAssetsProtected
    ThisWorkbook.Worksheets("Assets").Unprotect Password:=""
    RestoreProtection ThisWorkbook.Worksheets("Assets"), initialAssetsState
    TestResult = "PASSED=" & checks & vbLf & evidence
End Function

Public Function TestFailure(ByVal message As String) As String
    TestFailure = "FAILED=" & message & vbLf & "CHECKS=" & checks & vbLf & evidence
    On Error Resume Next
    Unload frmInventory
    Application.EnableEvents = False
    InventoryBusy = False
End Function

Public Sub TestExpect(ByVal title As String, ByVal passed As Boolean)
    checks = checks + 1
    evidence = evidence & title & "|" & CStr(passed) & vbLf
    If Not passed Then Err.Raise vbObjectError + 2920, , title
End Sub

Public Function TestAssetsTable() As ListObject
    Set TestAssetsTable = ThisWorkbook.Worksheets("Assets").ListObjects("Assets")
End Function

Public Function TestAddedUnit(ByVal serial As String, Optional ByVal automaticBin As Boolean = False) As Range
    Dim plan As Object, outcome As Object, r As Long, t As ListObject
    Set plan = PrepareScan("Add Units", serial, TestAssetType, TestLocation, automaticBin)
    If Not plan("Success") Then Err.Raise vbObjectError + 2921, , plan("Reason")
    Set outcome = CommitScan(plan, True)
    If Not outcome("Success") Then Err.Raise vbObjectError + 2922, , outcome("Reason")
    Set t = TestAssetsTable()
    For r = 1 To t.ListRows.Count
        If SafeText(t.DataBodyRange.Cells(r, 1).Value2) = serial Then
            Set TestAddedUnit = t.ListRows(r).Range
            Exit Function
        End If
    Next r
    Err.Raise vbObjectError + 2923, , "Added record not found."
End Function

Public Sub TestCheckRecord(ByVal asset As Range, ByVal serial As String)
    TestExpect serial & ": complete record", asset.Cells(1, 1).Value2 = serial And asset.Cells(1, 3).Value2 = TestAssetType And asset.Cells(1, 5).Value2 = TestLocation And asset.Cells(1, 6).Value2 = "Stock In"
    TestExpect serial & ": calculated barcode", asset.Cells(1, 2).HasFormula And asset.Cells(1, 2).Formula2 = "=A" & asset.Row And asset.Cells(1, 2).Value2 = serial
    TestExpect serial & ": serial and barcode formats", asset.Cells(1, 1).NumberFormat = "@" And asset.Cells(1, 2).NumberFormat = "General"
End Sub

Public Function TestMatchesOriginal(ByVal original As Variant, ByVal fixtureRowCount As Long) As Boolean
    Dim currentCells As Variant, fixtureRow As Long, fixtureCol As Long, occupied As Boolean
    currentCells = TestAssetsTable().DataBodyRange.Formula2
    For fixtureRow = 1 To fixtureRowCount
        occupied = False
        For fixtureCol = 1 To UBound(original, 2)
            If IsError(original(fixtureRow, fixtureCol)) Or Len(SafeText(original(fixtureRow, fixtureCol))) > 0 Then occupied = True
        Next fixtureCol
        If occupied Then
            For fixtureCol = 1 To UBound(original, 2)
                If Not ContentEqual(currentCells(fixtureRow, fixtureCol), original(fixtureRow, fixtureCol)) Then Exit Function
            Next fixtureCol
        End If
    Next fixtureRow
    TestMatchesOriginal = True
End Function

Public Sub TestCheckAddLog(ByVal start As Long, ByVal serial As String, ByVal rowNumber As Long)
    Dim log As Worksheet, r As Long, transaction As String, fields As Object
    Set log = ThisWorkbook.Worksheets("Change Log")
    TestExpect serial & ": exactly five direct edits logged", LogLastRow() = start + 5
    transaction = log.Cells(start + 1, 4).Value2
    Set fields = TextDictionary()
    For r = start + 1 To LogLastRow()
        TestExpect serial & ": log action and transaction " & r - start, log.Cells(r, 5).Value2 = "Add Units" And log.Cells(r, 6).Value2 = "Assets" And log.Cells(r, 9).Value2 = serial And log.Cells(r, 4).Value2 = transaction
        fields(log.Cells(r, 7).Value2) = True
    Next r
    TestExpect serial & ": log addresses match reused row", fields.Exists("A" & rowNumber) And fields.Exists("B" & rowNumber) And fields.Exists("C" & rowNumber) And fields.Exists("E" & rowNumber) And fields.Exists("F" & rowNumber)
End Sub

Public Sub TestFixture(ByVal fixtureRowCount As Long, Optional ByVal seed As Boolean = True, Optional ByVal protectedFixture As Boolean = False)
    Dim sh As Worksheet, t As ListObject, oldEvents As Boolean
    If Not sessionReady Then Err.Raise vbObjectError + 2931, , "Start a guarded test case first."
    oldEvents = Application.EnableEvents
    Application.EnableEvents = False: InventoryBusy = True
    Set sh = ThisWorkbook.Worksheets("Assets"): Set t = TestAssetsTable()
    sh.Unprotect Password:=""
    If t.AutoFilter.FilterMode Then t.AutoFilter.ShowAllData
    If Not t.DataBodyRange Is Nothing Then t.DataBodyRange.ClearContents
    t.Resize sh.Range("A1:F" & Application.Max(2, fixtureRowCount + 1))
    If Not t.DataBodyRange Is Nothing Then t.DataBodyRange.ClearContents
    If fixtureRowCount = 0 Then
        Do While t.ListRows.Count > 0
            t.ListRows(1).Delete
        Loop
    ElseIf seed Then
        sh.Range("A2:F2").Value2 = Array("_APPEND_SEED", "_APPEND_SEED", TestAssetType, 1, TestLocation, "Stock In")
    End If
    RestoreProtection sh, initialAssetsState
    If protectedFixture Then sh.Protect Password:="", UserInterfaceOnly:=True, AllowFiltering:=True
    expectedAssetsProtected = sh.ProtectContents
    InventoryBusy = False: Application.EnableEvents = oldEvents
    InitializeInventory
End Sub

