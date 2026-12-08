Attribute VB_Name = "modReports"
Option Explicit

Public Sub refresh_pivot_tables()
    Dim Sh As Worksheet, pt As PivotTable, state As Variant, errorNumber As Long, message As String
    Dim oldEvents As Boolean
    Set Sh = ThisWorkbook.Worksheets("Reports")
    state = ReadProtection(Sh)
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    Sh.Unprotect Password:=""
    For Each pt In Sh.PivotTables
        pt.RefreshTable
    Next pt
CleanUp:
    RestoreProtection Sh, state
    Application.EnableEvents = oldEvents
    If errorNumber <> 0 Then Err.Raise errorNumber, "PivotTable refresh", message
    Exit Sub
Failed:
    errorNumber = Err.Number: message = Err.Description
    Resume CleanUp
End Sub

