Attribute VB_Name = "modInventoryAudit"
Option Explicit

Private Type InventoryGuid
    A As Long
    B As Integer
    C As Integer
    D(0 To 7) As Byte
End Type
Private Declare PtrSafe Function CoCreateGuid Lib "ole32.dll" (ByRef identifier As InventoryGuid) As Long
Private Declare PtrSafe Function StringFromGUID2 Lib "ole32.dll" (ByRef identifier As InventoryGuid, ByVal buffer As LongPtr, ByVal length As Long) As Long
Private snapshots As Object
Public InventoryBusy As Boolean
Public Const AuditPassword As String = ""

Public Function TransactionId() As String
    Dim identifier As InventoryGuid, buffer As String
    If CoCreateGuid(identifier) <> 0 Then Err.Raise vbObjectError + 2200, , "Cannot create a change transaction ID."
    buffer = String$(39, vbNullChar)
    If StringFromGUID2(identifier, StrPtr(buffer), 39) = 0 Then Err.Raise vbObjectError + 2201, , "Cannot format a change transaction ID."
    TransactionId = Left$(buffer, 38)
End Function

Public Sub InitializeInventory()
    Dim Sh As Worksheet, state As Variant
    InventoryBusy = True
    On Error GoTo Failed
    With ThisWorkbook.Worksheets("Change Log")
        .Unprotect Password:=AuditPassword
        .Protect Password:=AuditPassword, UserInterfaceOnly:=True, AllowFiltering:=True
    End With
    For Each Sh In ThisWorkbook.Worksheets
        If Sh.Name = "Assets" Or Sh.Name = "Reports" Then
            state = ReadProtection(Sh)
            Sh.Unprotect Password:=""
            RestoreProtection Sh, state
        End If
    Next Sh
    Set snapshots = TextDictionary()
    For Each Sh In ThisWorkbook.Worksheets
        If Sh.Name <> "Change Log" Then snapshots.Add AuditSheetKey(Sh), CaptureContents(Sh)
    Next Sh
    InventoryBusy = False
    Exit Sub
Failed:
    InventoryBusy = False
    Err.Raise Err.Number, "Inventory initialization", Err.Description
End Sub

Public Function AuditReady() As Boolean
    AuditReady = Not snapshots Is Nothing
End Function

Public Function CaptureContents(ByVal Sh As Worksheet) As Object
    Dim entries As Object, used As Range, values As Variant, Row As Long, col As Long
    Dim item As Variant, cell As Range, pivots As Range, pt As PivotTable
    Set entries = TextDictionary()
    Set used = Sh.UsedRange
    For Each pt In Sh.PivotTables
        If pivots Is Nothing Then
            Set pivots = pt.TableRange2
        Else
            Set pivots = Application.Union(pivots, pt.TableRange2)
        End If
    Next pt
    values = used.Formula2
    For Row = 1 To used.Rows.Count
        For col = 1 To used.Columns.Count
            If used.CountLarge = 1 Then item = values Else item = values(Row, col)
            If IsError(item) Or Len(SafeText(item)) > 0 Then
                Set cell = used.Cells(Row, col)
                If Not IsGeneratedCell(cell, pivots) Then entries.Add cell.Address, item
            End If
        Next col
    Next Row
    Set CaptureContents = entries
End Function

Private Function IsGeneratedCell(ByVal cell As Range, ByVal pivots As Range) As Boolean
    Dim parent As Range
    If Not pivots Is Nothing Then
        If Not Application.Intersect(cell, pivots) Is Nothing Then
            IsGeneratedCell = True
            Exit Function
        End If
    End If
    'Spill children contain calculated results; their parent formula is logged.
    On Error Resume Next
    If cell.HasSpill Then
        Set parent = cell.SpillParent
        If Not parent Is Nothing Then IsGeneratedCell = (cell.Address <> parent.Address)
    End If
    On Error GoTo 0
End Function

Public Function ContentEqual(ByVal first As Variant, ByVal second As Variant) As Boolean
    ContentEqual = (VarType(first) = VarType(second) And SafeText(first) = SafeText(second))
    If Len(SafeText(first)) = 0 And Len(SafeText(second)) = 0 Then ContentEqual = True
End Function

Private Function AtAddress(ByVal entries As Object, ByVal Address As String) As Variant
    If entries.Exists(Address) Then AtAddress = entries(Address) Else AtAddress = Empty
End Function

Public Function LogLastRow() As Long
    With ThisWorkbook.Worksheets("Change Log")
        LogLastRow = .Cells(.Rows.Count, 1).End(xlUp).Row
    End With
End Function

Public Sub AuditCapture(ByVal Sh As Worksheet, ByVal action As String, ByVal transaction As String)
    Dim oldContents As Object, newContents As Object
    If snapshots Is Nothing Then Err.Raise vbObjectError + 2202, , "Change logging is not initialized. Reopen the workbook before editing."
    If Sh.Name = "Change Log" Then Exit Sub
    If snapshots.Exists(AuditSheetKey(Sh)) Then Set oldContents = snapshots(AuditSheetKey(Sh)) Else Set oldContents = TextDictionary()
    Set newContents = CaptureContents(Sh)
    AppendChanges Sh, oldContents, newContents, action, transaction
    If snapshots.Exists(AuditSheetKey(Sh)) Then snapshots.Remove AuditSheetKey(Sh)
    snapshots.Add AuditSheetKey(Sh), newContents
End Sub

Private Sub AppendChanges(ByVal Sh As Worksheet, ByVal oldContents As Object, ByVal newContents As Object, _
                          ByVal action As String, ByVal transaction As String)
    Dim Keys As Object, changes As Collection, key As Variant, Row As Long, field As Range
    Dim output() As Variant, oldItem As Variant, newItem As Variant, serial As String, assetType As String
    Dim log As Worksheet, start As Long, destination As Range
    Set Keys = TextDictionary(): Set changes = New Collection
    For Each key In oldContents.Keys: Keys(key) = True: Next key
    For Each key In newContents.Keys: Keys(key) = True: Next key
    For Each key In Keys.Keys
        If Not ContentEqual(AtAddress(oldContents, CStr(key)), AtAddress(newContents, CStr(key))) Then changes.Add CStr(key)
    Next key
    If changes.Count = 0 Then Exit Sub
    Set log = ThisWorkbook.Worksheets("Change Log")
    start = LogLastRow() + 1
    If start + changes.Count - 1 > log.Rows.Count Then Err.Raise vbObjectError + 2203, , "The Change Log is full. No change was accepted."
    ReDim output(1 To changes.Count, 1 To 12)
    For Row = 1 To changes.Count
        Set field = Sh.Range(changes(Row))
        oldItem = AtAddress(oldContents, changes(Row)): newItem = AtAddress(newContents, changes(Row))
        serial = vbNullString: assetType = vbNullString
        If Sh.Name = "Assets" And field.Row > 1 Then
            serial = SafeText(Sh.Cells(field.Row, 1).Value2)
            assetType = SafeText(Sh.Cells(field.Row, 3).Value2)
            If Len(serial) = 0 Then serial = SafeText(AtAddress(oldContents, Sh.Cells(field.Row, 1).Address))
            If Len(assetType) = 0 Then assetType = SafeText(AtAddress(oldContents, Sh.Cells(field.Row, 3).Address))
        End If
        output(Row, 1) = CDbl(Now)
        output(Row, 2) = Environ$("USERNAME"): output(Row, 3) = Environ$("COMPUTERNAME")
        output(Row, 4) = transaction: output(Row, 5) = action: output(Row, 6) = Sh.Name
        output(Row, 7) = field.Address(False, False)
        output(Row, 8) = SafeText(Sh.Cells(1, field.Column).Value2)
        output(Row, 9) = serial: output(Row, 10) = assetType
        output(Row, 11) = SafeText(oldItem): output(Row, 12) = SafeText(newItem)
    Next Row
    Set destination = log.Cells(start, 1).Resize(changes.Count, 12)
    destination.NumberFormat = "@"
    destination.Value2 = output
    log.Cells(start, 1).Resize(changes.Count, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
End Sub

Public Sub AuditResetSheet(ByVal Sh As Worksheet)
    If snapshots Is Nothing Then Exit Sub
    If snapshots.Exists(AuditSheetKey(Sh)) Then snapshots.Remove AuditSheetKey(Sh)
    snapshots.Add AuditSheetKey(Sh), CaptureContents(Sh)
End Sub

Public Function AuditSheetKey(ByVal Sh As Worksheet) As String
    Dim property As Object
    AuditSheetKey = Sh.CodeName
    If Not IsTemporaryPivotDetail(Sh) Then Exit Function
    For Each property In Sh.CustomProperties
        If property.Name = "ASAPPivotDetailAuditKey" Then
            AuditSheetKey = "PivotDetail:" & CStr(property.Value)
            Exit Function
        End If
    Next property
End Function

Public Sub AuditForgetSheet(ByVal sheetKey As String)
    If snapshots Is Nothing Then Exit Sub
    If snapshots.Exists(sheetKey) Then snapshots.Remove sheetKey
End Sub

Public Sub HandleWorkbookChange(ByVal Sh As Object, ByVal Target As Range)
    Dim oldEvents As Boolean, message As String, oldContents As Object, current As Object, Keys As Object, key As Variant
    If InventoryBusy Or Sh.Name = "Change Log" Then Exit Sub
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    InventoryBusy = True: Application.EnableEvents = False
    AuditCapture Sh, "Cell edit", TransactionId()
    If Sh.Name = "Assets" Then refresh_pivot_tables
Done:
    Application.EnableEvents = oldEvents: InventoryBusy = False
    Exit Sub
Failed:
    message = Err.Description
    'Restore direct cell contents if the log cannot accept the edit.
    On Error Resume Next
    If Not snapshots Is Nothing Then
        Set oldContents = snapshots(AuditSheetKey(Sh))
        Set current = CaptureContents(Sh): Set Keys = TextDictionary()
        For Each key In oldContents.Keys: Keys(key) = True: Next key
        For Each key In current.Keys: Keys(key) = True: Next key
        For Each key In Keys.Keys
            If Not ContentEqual(AtAddress(oldContents, CStr(key)), AtAddress(current, CStr(key))) Then Sh.Range(key).Formula2 = AtAddress(oldContents, CStr(key))
        Next key
    End If
    MsgBox "The edit could not be accepted: " & message, vbCritical, "Inventory change logging"
    On Error GoTo 0
    GoTo Done
End Sub

Public Sub AuditBeforeSave()
    Dim Sh As Worksheet, transaction As String, oldEvents As Boolean
    If InventoryBusy Then Exit Sub
    If snapshots Is Nothing Then Err.Raise vbObjectError + 2204, , "Change logging is not initialized. Reopen this workbook."
    transaction = TransactionId(): oldEvents = Application.EnableEvents
    On Error GoTo Failed
    InventoryBusy = True: Application.EnableEvents = False
    For Each Sh In ThisWorkbook.Worksheets
        If Sh.Name <> "Change Log" Then AuditCapture Sh, "Cell edit before save", transaction
    Next Sh
    Application.EnableEvents = oldEvents: InventoryBusy = False
    Exit Sub
Failed:
    Application.EnableEvents = oldEvents: InventoryBusy = False
    Err.Raise Err.Number, "Change logging before save", Err.Description
End Sub


