VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Workbook_Open()
    On Error GoTo Failed
    InitializeInventory
    BindInventoryButton
    refresh_pivot_tables
    RememberActivePivotSelection ActiveSheet
    Exit Sub
Failed:
    MsgBox "Inventory could not initialize: " & Err.Description, vbCritical, "ASAP Inventory"
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    HandleWorkbookChange Sh, Target
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    On Error GoTo Failed
    AuditBeforeSave
    ReprotectInventorySheets
    Exit Sub
Failed:
    Cancel = True
    MsgBox "Save cancelled: " & Err.Description, vbCritical, "ASAP Inventory"
End Sub

Private Sub Workbook_NewSheet(ByVal Sh As Object)
    TrackNewPivotDetail Sh
    If TypeOf Sh Is Worksheet Then
        If AuditReady() Then AuditResetSheet Sh
    End If
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    RememberPivotSelection Sh, Target
End Sub

Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    RememberPivotSelection Sh, Target
End Sub

Private Sub Workbook_SheetBeforeRightClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    RememberPivotSelection Sh, Target
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    RememberActivePivotSelection Sh
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    Dim message As String
    message = DeleteDepartedPivotDetail(Sh)
    If Len(message) > 0 Then MsgBox "The temporary PivotTable detail sheet was kept: " & message, vbExclamation, "ASAP Inventory"
End Sub
