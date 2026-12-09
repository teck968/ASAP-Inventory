VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmInventory 
   Caption         =   "ASAP Inventory"
   ClientHeight    =   7695
   ClientLeft      =   2295
   ClientTop       =   6975
   ClientWidth     =   10800
   OleObjectBlob   =   "frmInventory.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmInventory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private processing As Boolean

Private Sub UserForm_Initialize()
    Dim control As Object, page As Object, pageIndex As Long
    Me.Width = 552: Me.Height = 414
    Me.Zoom = 100
    For Each control In Me.Controls
        control.Font.Name = "Segoe UI": control.Font.Size = 10
    Next control
    For Each page In tabs.Pages
        For Each control In page.Controls
            control.Font.Name = "Segoe UI": control.Font.Size = 10
        Next control
    Next page
    For pageIndex = 0 To 4
        With tabs.Pages(pageIndex).Controls("lblFeedback" & pageIndex)
            .Font.Size = 18: .Font.Bold = True
            .WordWrap = True
        End With
        ArrangeFeedback pageIndex
    Next pageIndex
    lblTitle.Caption = "ASAP Inventory - scan a unit, press Enter or click OK"
    lblTitle.Font.Size = 13: lblTitle.Font.Bold = True
    chkAutoBin.Value = False
    RefreshLists
    tabs.Value = 0
    FitToWindow
End Sub

Private Sub FitToWindow()
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (Application.Width - Me.Width) / 2
    Me.Top = Application.Top + (Application.Height - Me.Height) / 2
End Sub

Private Sub UserForm_Activate()
    FocusScanner
End Sub

Private Sub tabs_Change()
    If Not processing Then RefreshLists
    FocusScanner
End Sub

Public Sub RefreshLists()
    Dim entries As Object, types As Object, destinations As Object, key As Variant
    Dim addLocation As String, inLocation As String, selectedType As String, destination As String
    On Error GoTo Failed
    addLocation = cboAddLocation.Value: inLocation = cboInLocation.Value
    selectedType = cboAddType.Value: destination = cboOutLocation.Value
    cboAddLocation.Clear: cboInLocation.Clear: cboAddType.Clear: cboOutLocation.Clear
    Set entries = InventoryLocations(): Set types = InventoryTypes(): Set destinations = DestinationLocations()
    For Each key In entries.Keys
        cboAddLocation.AddItem key: cboInLocation.AddItem key
    Next key
    For Each key In types.Keys: cboAddType.AddItem key: Next key
    For Each key In destinations.Keys: cboOutLocation.AddItem key: Next key
    If entries.Exists(addLocation) Then cboAddLocation.Value = addLocation Else cboAddLocation.ListIndex = 0
    If entries.Exists(inLocation) Then cboInLocation.Value = inLocation Else cboInLocation.ListIndex = 0
    If types.Exists(selectedType) Then cboAddType.Value = selectedType
    If destinations.Exists(destination) Then cboOutLocation.Value = destination
    Exit Sub
Failed:
    SetFeedback tabs.Value, False, Err.Description
End Sub

Public Sub SubmitScan(ByVal page As Long)
    Dim scanner As MSForms.TextBox, plan As Object, outcome As Object, confirmed As Boolean
    Dim resultList As MSForms.ListBox, Count As MSForms.label
    If processing Then Exit Sub
    processing = True
    On Error GoTo Failed
    Set scanner = ScannerControl(page)
    Select Case page
        Case 0: Set plan = PrepareScan("Find Units", scanner.Value)
        Case 1: Set plan = PrepareScan("Add Units", scanner.Value, cboAddType.Value, cboAddLocation.Value, chkAutoBin.Value)
        Case 2: Set plan = PrepareScan("Check In Units", scanner.Value, "", cboInLocation.Value)
        Case 3: Set plan = PrepareScan("Check Out Units", scanner.Value, "", cboOutLocation.Value)
        Case 4: Set plan = PrepareScan("Assign Bins", scanner.Value)
    End Select
    If Not plan("Success") Then SetFeedback page, False, plan("Reason"): GoTo Done
    confirmed = False
    If plan("RequiresConfirmation") Then
        confirmed = (MsgBox("Create " & plan("AssetType") & " bin " & plan("Bin") & " at " & plan("Location") & "?", _
            vbYesNo + vbQuestion + vbDefaultButton2, "Confirm new bin") = vbYes)
    End If
    Set outcome = CommitScan(plan, confirmed)
    SetFeedback page, outcome("Success"), outcome("Reason")
    If outcome("Success") And page > 0 Then
        Set resultList = tabs.Pages(page).Controls("lstResults" & page)
        Set Count = tabs.Pages(page).Controls("lblCount" & page)
        resultList.AddItem outcome("Serial"), 0
        resultList.List(0, 1) = outcome("AssetType")
        resultList.List(0, 2) = outcome("Location")
        If page <> 3 Then
            If CLng(outcome("Bin")) > 0 Then resultList.List(0, 3) = outcome("Bin")
        End If
        resultList.ListIndex = 0
        Count.Caption = "Successfully processed: " & resultList.ListCount
    End If
Done:
    scanner.Value = vbNullString
    processing = False
    FocusScanner
    Exit Sub
Failed:
    SetFeedback page, False, Err.Description
    If Not scanner Is Nothing Then scanner.Value = vbNullString
    processing = False
    FocusScanner
End Sub

Private Sub SetFeedback(ByVal page As Long, ByVal success As Boolean, ByVal message As String)
    With tabs.Pages(page).Controls("lblFeedback" & page)
        .Caption = message
        If success Then .ForeColor = RGB(0, 110, 55) Else .ForeColor = RGB(180, 30, 30)
    End With
    ArrangeFeedback page
End Sub

Private Sub ArrangeFeedback(ByVal page As Long)
    Dim feedback As MSForms.label, resultList As MSForms.ListBox
    Dim feedbackWidth As Single, headingTop As Single, resultBottom As Single, col As Long
    Set feedback = tabs.Pages(page).Controls("lblFeedback" & page)
    feedbackWidth = feedback.Width
    'Measure at the existing font size, then restore the fixed message width.
    feedback.AutoSize = True
    feedback.Width = feedbackWidth
    feedback.AutoSize = False
    feedback.Width = feedbackWidth
    feedback.Height = Application.Max(24, Application.Min(48, feedback.Height))
    If page = 0 Then Exit Sub
    headingTop = feedback.Top + feedback.Height + 4
    For col = 0 To IIf(page = 3, 2, 3)
        tabs.Pages(page).Controls("lblHeader" & page & "_" & col).Top = headingTop
    Next col
    Set resultList = tabs.Pages(page).Controls("lstResults" & page)
    resultBottom = tabs.Pages(page).Controls("lblCount" & page).Top - 8
    resultList.Top = headingTop + 18
    resultList.Height = resultBottom - resultList.Top
End Sub

Private Function ScannerControl(ByVal page As Long) As MSForms.TextBox
    Select Case page
        Case 0: Set ScannerControl = txtFind
        Case 1: Set ScannerControl = txtAdd
        Case 2: Set ScannerControl = txtCheckIn
        Case 3: Set ScannerControl = txtCheckOut
        Case 4: Set ScannerControl = txtAssign
    End Select
End Function

Public Sub FocusScanner()
    On Error Resume Next
    ScannerControl(tabs.Value).SetFocus
    On Error GoTo 0
End Sub

Private Sub txtFind_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: SubmitScan 0
End Sub
Private Sub txtAdd_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: SubmitScan 1
End Sub
Private Sub txtCheckIn_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: SubmitScan 2
End Sub
Private Sub txtCheckOut_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: SubmitScan 3
End Sub
Private Sub txtAssign_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then KeyCode = 0: SubmitScan 4
End Sub

Private Sub cmdOK0_Click()
    SubmitScan 0
End Sub
Private Sub cmdOK1_Click()
    SubmitScan 1
End Sub
Private Sub cmdOK2_Click()
    SubmitScan 2
End Sub
Private Sub cmdOK3_Click()
    SubmitScan 3
End Sub
Private Sub cmdOK4_Click()
    SubmitScan 4
End Sub

Private Sub cboAddType_Change()
    If Not processing Then FocusScanner
End Sub
Private Sub cboAddLocation_Change()
    If Not processing Then FocusScanner
End Sub
Private Sub cboInLocation_Change()
    If Not processing Then FocusScanner
End Sub
Private Sub cboOutLocation_Change()
    If Not processing Then FocusScanner
End Sub
Private Sub chkAutoBin_Click()
    If Not processing Then FocusScanner
End Sub
Private Sub cmdRefresh_Click()
    RefreshLists
    FocusScanner
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub

