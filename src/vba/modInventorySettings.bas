Attribute VB_Name = "modInventorySettings"
Option Explicit

Public Function InventoryLocations() As Object
    Dim entries As Object, Sh As Worksheet, last As Long, Row As Long, Text As String
    Set entries = TextDictionary()
    Set Sh = ThisWorkbook.Worksheets("Settings")
    last = Sh.Cells(Sh.Rows.Count, 1).End(xlUp).Row
    For Row = 2 To last
        If IsError(Sh.Cells(Row, 1).Value2) Then Err.Raise vbObjectError + 2100, , "Invalid inventory location in Settings."
        Text = Trim$(SafeText(Sh.Cells(Row, 1).Value2))
        If Len(Text) = 0 Then Err.Raise vbObjectError + 2101, , "Inventory locations in Settings must be nonblank."
        If entries.Exists(Text) Then Err.Raise vbObjectError + 2102, , "Duplicate inventory location in Settings: " & Text
        entries.Add Text, Text
    Next Row
    If entries.Count = 0 Then Err.Raise vbObjectError + 2103, , "Add at least one inventory location in Settings."
    Set InventoryLocations = entries
End Function

Public Function InventoryTypes() As Object
    Dim entries As Object, Sh As Worksheet, last As Long, Row As Long, Text As String
    Set entries = TextDictionary()
    Set Sh = ThisWorkbook.Worksheets("Settings")
    last = Application.Max(Sh.Cells(Sh.Rows.Count, 3).End(xlUp).Row, Sh.Cells(Sh.Rows.Count, 4).End(xlUp).Row)
    For Row = 2 To last
        If IsError(Sh.Cells(Row, 3).Value2) Then Err.Raise vbObjectError + 2110, , "Invalid asset type in Settings."
        Text = Trim$(SafeText(Sh.Cells(Row, 3).Value2))
        If Len(Text) = 0 Then Err.Raise vbObjectError + 2111, , "Asset types in Settings must be nonblank."
        If entries.Exists(Text) Then Err.Raise vbObjectError + 2112, , "Duplicate asset type in Settings: " & Text
        entries.Add Text, Sh.Cells(Row, 4).Value2
    Next Row
    If entries.Count = 0 Then Err.Raise vbObjectError + 2113, , "Add asset types and bin capacities in Settings."
    Set InventoryTypes = entries
End Function

Public Function DestinationLocations() As Object
    Dim entries As Object, Sh As Worksheet, last As Long, Row As Long, Text As String
    Set entries = TextDictionary()
    Set Sh = ThisWorkbook.Worksheets("Validation")
    last = Sh.Cells(Sh.Rows.Count, 9).End(xlUp).Row
    For Row = 1 To last
        If Not IsError(Sh.Cells(Row, 9).Value2) Then
            Text = Trim$(SafeText(Sh.Cells(Row, 9).Value2))
            If Len(Text) > 0 And Not entries.Exists(Text) Then entries.Add Text, Text
        End If
    Next Row
    Set DestinationLocations = entries
End Function

Public Function AssetRecords() As Variant
    Dim assets As ListObject
    Set assets = ThisWorkbook.Worksheets("Assets").ListObjects("Assets")
    If Not assets.DataBodyRange Is Nothing Then AssetRecords = assets.DataBodyRange.Value2
End Function

Public Function ReadProtection(ByVal Sh As Worksheet) As Variant
    With Sh.Protection
        ReadProtection = Array(Sh.ProtectDrawingObjects, Sh.ProtectContents, Sh.ProtectScenarios, Sh.EnableSelection, _
            .AllowFormattingCells, .AllowFormattingColumns, .AllowFormattingRows, .AllowInsertingColumns, _
            .AllowInsertingRows, .AllowInsertingHyperlinks, .AllowDeletingColumns, .AllowDeletingRows, _
            .AllowSorting, .AllowFiltering, .AllowUsingPivotTables)
    End With
End Function

Public Sub RestoreProtection(ByVal Sh As Worksheet, ByVal state As Variant)
    If state(0) Or state(1) Or state(2) Then
        Sh.Protect Password:="", DrawingObjects:=state(0), Contents:=state(1), Scenarios:=state(2), _
            UserInterfaceOnly:=True, AllowFormattingCells:=state(4), AllowFormattingColumns:=state(5), _
            AllowFormattingRows:=state(6), AllowInsertingColumns:=state(7), AllowInsertingRows:=state(8), _
            AllowInsertingHyperlinks:=state(9), AllowDeletingColumns:=state(10), AllowDeletingRows:=state(11), _
            AllowSorting:=state(12), AllowFiltering:=state(13), AllowUsingPivotTables:=state(14)
    End If
    Sh.EnableSelection = state(3)
End Sub

Public Sub ReprotectInventorySheets()
    ReprotectSheet "Assets"
    ReprotectSheet "Reports"
    ReprotectSheet "Change Log"
End Sub

Private Sub ReprotectSheet(ByVal sheetName As String)
    Dim Sh As Worksheet, state As Variant
    'Protection is best effort. Each sheet is independent and save may continue.
    On Error Resume Next
    Set Sh = ThisWorkbook.Worksheets(sheetName)
    If Sh Is Nothing Then Exit Sub
    If Sh.ProtectContents Then Exit Sub
    state = ReadProtection(Sh)
    state(0) = True: state(1) = True: state(2) = True
    RestoreProtection Sh, state
    On Error GoTo 0
End Sub

