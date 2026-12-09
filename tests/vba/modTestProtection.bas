Option Explicit

Public Function RunCase(ByVal caseName As String) As String
    Dim assets As Worksheet, reports As Worksheet, assetState As Variant, reportState As Variant
    Dim afterState As Variant, i As Long, renamed As Boolean, message As String
    Dim log As Worksheet, logState As Variant
    On Error GoTo Failed
    TestBegin caseName
    Set assets = ThisWorkbook.Worksheets("Assets")
    Set reports = ThisWorkbook.Worksheets("Reports")
    Set log = ThisWorkbook.Worksheets("Change Log")
    assetState = ReadProtection(assets): reportState = ReadProtection(reports)
    logState = ReadProtection(log)
    assets.Unprotect Password:="": reports.Unprotect Password:="": log.Unprotect Password:=""
    Select Case caseName
    Case "SaveProtection"
        ReprotectInventorySheets
        TestExpect "All three sheets are protected", assets.ProtectContents And reports.ProtectContents And log.ProtectContents
        TestExpect "All three sheets permit macro writes", assets.ProtectionMode And reports.ProtectionMode And log.ProtectionMode
        afterState = ReadProtection(assets)
        For i = 3 To 14
            TestExpect "Assets permission retained " & i, afterState(i) = assetState(i)
        Next i
        afterState = ReadProtection(reports)
        For i = 3 To 14
            TestExpect "Reports permission retained " & i, afterState(i) = reportState(i)
        Next i
        afterState = ReadProtection(log)
        For i = 3 To 14
            TestExpect "Change Log permission retained " & i, afterState(i) = logState(i)
        Next i
        assets.Unprotect Password:="": reports.Unprotect Password:="": log.Unprotect Password:=""
        TestExpect "All three sheets unprotect with no password", Not assets.ProtectContents And Not reports.ProtectContents And Not log.ProtectContents
    Case "ProtectionFailure"
        assets.Name = "Assets temporarily unavailable": renamed = True
        ReprotectInventorySheets
        TestExpect "Failure of one sheet does not block the others", reports.ProtectContents And log.ProtectContents
        TestExpect "Protection failure returns normally with events enabled", Application.EnableEvents And Not InventoryBusy
        assets.Name = "Assets": renamed = False
    Case Else
        Err.Raise vbObjectError + 2932, , "Unknown test case: " & caseName
    End Select
    assets.Unprotect Password:="": reports.Unprotect Password:="": log.Unprotect Password:=""
    RestoreProtection assets, assetState: RestoreProtection reports, reportState: RestoreProtection log, logState
    RunCase = TestResult()
    Exit Function
Failed:
    message = Err.Description
    On Error Resume Next
    If renamed Then assets.Name = "Assets"
    RunCase = TestFailure(message)
End Function
