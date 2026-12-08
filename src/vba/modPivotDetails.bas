Attribute VB_Name = "modPivotDetails"
Option Explicit

Private Const DetailMarker As String = "ASAPTemporaryPivotDetail"
Private pivotSelection As Range

Private Function HasNumberedName(ByVal Name As String, ByVal prefix As String) As Boolean
    Dim suffix As String, index As Long
    If Left$(Name, Len(prefix)) <> prefix Then Exit Function
    suffix = Mid$(Name, Len(prefix) + 1)
    If Len(suffix) = 0 Then Exit Function
    For index = 1 To Len(suffix)
        If Mid$(suffix, index, 1) < "0" Or Mid$(suffix, index, 1) > "9" Then Exit Function
    Next index
    HasNumberedName = True
End Function

Public Sub RememberPivotSelection(ByVal Sh As Object, ByVal Target As Range)
    Dim pt As PivotTable
    Set pivotSelection = Nothing
    On Error GoTo Done
    If Not TypeOf Sh Is Worksheet Then Exit Sub
    If Not Sh.parent Is ThisWorkbook Then Exit Sub
    If Not Target.parent Is Sh Then Exit Sub
    Set pt = Target.Cells(1, 1).PivotTable
    If Not pt Is Nothing Then Set pivotSelection = Target.Cells(1, 1)
Done:
End Sub

Public Sub RememberActivePivotSelection(ByVal Sh As Object)
    Set pivotSelection = Nothing
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    RememberPivotSelection Sh, Application.Selection
End Sub

Private Function IsNativeDetailLayout(ByVal Sh As Worksheet, ByVal detailTable As ListObject) As Boolean
    Dim used As Range, tableRange As Range
    Set used = Sh.UsedRange
    Set tableRange = detailTable.Range
    If tableRange.Column <> 1 Then Exit Function
    If tableRange.Row = 1 Then
        IsNativeDetailLayout = (tableRange.Address = used.Address)
        Exit Function
    End If
    'Excel's interactive drill-through adds a descriptive title above the table.
    If tableRange.Row <> 3 Or used.Row <> 1 Or used.Column <> 1 Then Exit Function
    If used.Columns.Count <> tableRange.Columns.Count Then Exit Function
    If used.Rows.Count <> tableRange.Rows.Count + 2 Then Exit Function
    If Not SafeText(Sh.Range("A1").Value2) Like "Details for *" Then Exit Function
    If Application.CountA(Sh.Range("A1").Resize(1, tableRange.Columns.Count)) <> 1 Then Exit Function
    If Application.CountA(Sh.Range("A2").Resize(1, tableRange.Columns.Count)) <> 0 Then Exit Function
    IsNativeDetailLayout = True
End Function

Public Sub TrackNewPivotDetail(ByVal Sh As Object)
    Dim pt As PivotTable, detailTable As ListObject, field As PivotField, col As ListColumn
    On Error GoTo Done
    If Not TypeOf Sh Is Worksheet Then GoTo Done
    If Not Sh.parent Is ThisWorkbook Then GoTo Done
    If Not (HasNumberedName(Sh.Name, "Detail") Or HasNumberedName(Sh.Name, "Sheet")) Then GoTo Done
    If pivotSelection Is Nothing Then GoTo Done
    Set pt = pivotSelection.PivotTable
    If pt Is Nothing Then GoTo Done
    If Not pt.parent.parent Is ThisWorkbook Then GoTo Done
    'Native Show Details has already populated one table when NewSheet fires.
    'A manually inserted blank sheet, or a name alone, never qualifies.
    If Sh.ListObjects.Count <> 1 Then GoTo Done
    Set detailTable = Sh.ListObjects(1)
    If Not (HasNumberedName(detailTable.Name, "Table") Or HasNumberedName(detailTable.Name, "Table_Detail")) Then GoTo Done
    If detailTable.SourceType <> xlSrcRange Then GoTo Done
    If Sh.ProtectContents Then GoTo Done
    'Native detail cells are values; copied inventory tables contain formulas.
    If IsNull(detailTable.Range.HasFormula) Then GoTo Done
    If detailTable.Range.HasFormula Then GoTo Done
    If Not IsNativeDetailLayout(Sh, detailTable) Then GoTo Done
    If detailTable.ListColumns.Count <> pt.PivotFields.Count Then GoTo Done
    For Each col In detailTable.ListColumns
        Set field = Nothing
        Set field = pt.PivotFields(col.Name)
        If field Is Nothing Then GoTo Done
        If field.SourceName <> col.Name Then GoTo Done
    Next col
    Sh.CustomProperties.Add DetailMarker, "1"
    'Excel can assign a new detail sheet's CodeName lazily. Keep its audit key stable.
    Sh.CustomProperties.Add "ASAPPivotDetailAuditKey", TransactionId()
    Sh.Tab.Color = RGB(255, 192, 0)
Done:
    Set pivotSelection = Nothing
End Sub

Public Function IsTemporaryPivotDetail(ByVal Sh As Object) As Boolean
    Dim property As Object
    On Error GoTo Done
    If Not TypeOf Sh Is Worksheet Then Exit Function
    If Not Sh.parent Is ThisWorkbook Then Exit Function
    'Never treat an inventory sheet as disposable, even if a marker is copied.
    Select Case Sh.Name
        Case "Assets", "Reports", "Shipments", "Inventory", "Supply", "Validation", "Settings", "Change Log"
            Exit Function
    End Select
    For Each property In Sh.CustomProperties
        If property.Name = DetailMarker And property.Value = "1" Then
            IsTemporaryPivotDetail = True
            Exit Function
        End If
    Next property
Done:
End Function

Public Function DeleteDepartedPivotDetail(ByVal Sh As Object) As String
    Dim oldEvents As Boolean, oldAlerts As Boolean, message As String, sheetKey As String
    If Not IsTemporaryPivotDetail(Sh) Then Exit Function
    If ActiveSheet Is Sh Then Exit Function
    oldEvents = Application.EnableEvents: oldAlerts = Application.DisplayAlerts
    On Error GoTo Failed
    sheetKey = AuditSheetKey(Sh)
    'Retain any direct edits made while reviewing the temporary detail sheet.
    If AuditReady() Then AuditCapture Sh, "Cell edit", TransactionId()
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Sh.Delete
    AuditForgetSheet sheetKey
Done:
    Application.DisplayAlerts = oldAlerts: Application.EnableEvents = oldEvents
    DeleteDepartedPivotDetail = message
    Exit Function
Failed:
    message = Err.Description
    GoTo Done
End Function

