Option Explicit

Public Function RunCase(ByVal caseName As String) As String
    Dim t As ListObject, sh As Worksheet, asset As Range, original As Variant, initialRowCount As Long, last As Long
    Dim before As Long, i As Long, plan As Object, outcome As Object, originalProtection As Boolean, savedProtection As Variant
    Dim report As Worksheet, page As Object, control As Object, pageIndex As Long, rightEdge As Double, bottomEdge As Double
    Dim pt As PivotTable, valueCell As Range, candidate As Range, detail As Worksheet, sheetCount As Long
    Dim feedback As Object, feedbackHeight As Double, feedbackWidth As Double, feedbackCaption As String
    Dim settings As Worksheet, settingValues As Variant, settingState As Variant, initialGridTop As Double
    On Error GoTo Failed
    TestBegin caseName
    Set sh = ThisWorkbook.Worksheets("Assets")
    Select Case caseName
    Case "ScannerFocus"
        'ActiveControl verifies selection inside the form, not Windows keyboard focus.
        'Confirm immediate typing separately through the real worksheet launch paths.
        ShowInventory
        TestExpect "Form selects serial field on opening (active control: " & frmInventory.tabs.SelectedItem.ActiveControl.Name & ")", frmInventory.tabs.SelectedItem.ActiveControl.Name = "txtFind"
        frmInventory.tabs.Value = 1
        TestExpect "Form selects Add serial field on tab change (active control: " & frmInventory.tabs.SelectedItem.ActiveControl.Name & ")", frmInventory.tabs.SelectedItem.ActiveControl.Name = "txtAdd"
        frmInventory.Hide
        ShowInventory
        TestExpect "Form selects serial field on reopening (active control: " & frmInventory.tabs.SelectedItem.ActiveControl.Name & ")", frmInventory.tabs.SelectedItem.ActiveControl.Name = "txtAdd"
        Unload frmInventory
    Case "PivotDetails"
        Set report = ThisWorkbook.Worksheets("Reports")
        sheetCount = ThisWorkbook.Worksheets.Count
        TestExpect "All three report PivotTables retained", report.PivotTables.Count = 3
        For Each pt In report.PivotTables
            Set valueCell = Nothing
            For Each candidate In pt.DataBodyRange.Cells
                If IsNumeric(candidate.Value2) Then
                    If candidate.Value2 > 0 Then Set valueCell = candidate: Exit For
                End If
            Next candidate
            TestExpect "Report has a populated detail value: " & pt.Name, Not valueCell Is Nothing
            Application.GoTo valueCell, True
            RememberPivotSelection report, valueCell
            valueCell.ShowDetail = True
            Set detail = ActiveSheet
            TestExpect "Native detail identified after column removal: " & pt.Name, IsTemporaryPivotDetail(detail) And detail.Tab.Color = RGB(255, 192, 0)
            TestExpect "Drill-through has five fields without Barcodes: " & pt.Name, detail.ListObjects(1).ListColumns.Count = 5 And detail.ListObjects(1).ListColumns(2).Name = "TYPE"
            report.Activate
            TestExpect "Temporary detail removed when leaving: " & pt.Name, ThisWorkbook.Worksheets.Count = sheetCount And ActiveSheet.Name = "Reports"
        Next pt
    Case "CompactLayout"
        Load frmInventory
        TestExpect "Compact fixed frame with no text zoom", Abs(frmInventory.Width - 552) <= 0.5 And Abs(frmInventory.Height - 414) <= 0.5 And frmInventory.Zoom = 100
        TestExpect "All five operation tabs retained", frmInventory.tabs.Pages.Count = 5
        TestExpect "Title remains readable", frmInventory.lblTitle.Font.Size = 13 And frmInventory.lblTitle.Font.Bold
        TestExpect "Tabs fit inside compact frame", frmInventory.tabs.Left + frmInventory.tabs.Width <= frmInventory.InsideWidth And frmInventory.tabs.Top + frmInventory.tabs.Height <= frmInventory.InsideHeight
        For i = 0 To 1
            Set control = frmInventory.Controls(IIf(i = 0, "cmdClose", "cmdRefresh"))
            TestExpect "Bottom button remains usable: " & control.Name, control.Visible And control.Enabled And control.Width >= 100 And control.Height >= 24 And control.Left >= 0 And control.Top >= 0 And control.Top + control.Height <= frmInventory.InsideHeight And control.Left + control.Width <= frmInventory.InsideWidth
        Next i
        For pageIndex = 0 To 4
            Set page = frmInventory.tabs.Pages(pageIndex)
            TestExpect "Feedback remains large and bold on page " & pageIndex, page.Controls("lblFeedback" & pageIndex).Font.Size = 18 And page.Controls("lblFeedback" & pageIndex).Font.Bold And page.Controls("lblFeedback" & pageIndex).WordWrap
            TestExpect "OK button retains its usable size on page " & pageIndex, page.Controls("cmdOK" & pageIndex).Width = 76 And page.Controls("cmdOK" & pageIndex).Height = 28
            For Each control In page.Controls
                rightEdge = control.Left + control.Width: bottomEdge = control.Top + control.Height
                TestExpect "Control fits page: " & control.Name, control.Left >= 0 And control.Top >= 0 And rightEdge <= page.InsideWidth And bottomEdge <= page.InsideHeight
                TestExpect "Text remains readable: " & control.Name, control.Font.Size >= 10
            Next control
            If pageIndex > 0 Then
                TestExpect "Scrollable results remain useful on page " & pageIndex, page.Controls("lstResults" & pageIndex).Height >= 74 And page.Controls("lstResults" & pageIndex).Width >= 494
                Set feedback = page.Controls("lblFeedback" & pageIndex)
                TestExpect "Single-line status has no blank reserved line on page " & pageIndex, feedback.Height = 24 And page.Controls("lblHeader" & pageIndex & "_0").Top - feedback.Top - feedback.Height = 4
                initialGridTop = page.Controls("lstResults" & pageIndex).Top
                Set settings = ThisWorkbook.Worksheets("Settings")
                settingValues = settings.Range("A2:A3").Formula2: settingState = ReadProtection(settings)
                Application.EnableEvents = False
                settings.Unprotect Password:=""
                settings.Range("A2:A3").Value2 = "TEST LOCATION WITH A LONG NAME"
                Application.EnableEvents = True
                frmInventory.tabs.Value = pageIndex
                frmInventory.RefreshLists
                TestExpect "Wrapped feedback expands its space on page " & pageIndex, feedback.Height = 48 And feedback.Width = 494 And page.Controls("lstResults" & pageIndex).Top = initialGridTop + 24
                TestExpect "Wrapped feedback preserves usable results on page " & pageIndex, page.Controls("lstResults" & pageIndex).Height >= 74
                feedbackHeight = feedback.Height: feedbackWidth = feedback.Width
                feedback.AutoSize = True: feedback.Width = feedbackWidth
                TestExpect "Wrapped message fits its measured height on page " & pageIndex, feedback.Height <= feedbackHeight
                feedback.AutoSize = False: feedback.Width = feedbackWidth: feedback.Height = feedbackHeight
                Application.EnableEvents = False
                settings.Range("A2:A3").Formula2 = settingValues
                RestoreProtection settings, settingState
                Application.EnableEvents = True
                frmInventory.RefreshLists
                frmInventory.SubmitScan pageIndex
                TestExpect "Short feedback restores the raised grid on page " & pageIndex, feedback.Height = 24 And page.Controls("lstResults" & pageIndex).Top = initialGridTop And feedback.Font.Size = 18 And Abs(frmInventory.Height - 414) <= 0.5
            End If
        Next pageIndex
        Unload frmInventory
    Case "ScannerAppend"
        TestFixture 2
            Load frmInventory
            frmInventory.tabs.Value = 1
            frmInventory.cboAddType.Value = TestAssetType: frmInventory.cboAddLocation.Value = TestLocation
            TestExpect "Scanner automatic bins still default off", Not frmInventory.chkAutoBin.Value
            frmInventory.txtAdd.Value = "_APPEND_UI_OK": frmInventory.cmdOK1.Value = True
            TestExpect "Scanner OK reuses trailing empty row", sh.Range("A3").Value2 = "_APPEND_UI_OK" And TestAssetsTable().ListRows.Count = 2 And frmInventory.tabs.Pages(1).Controls("lstResults1").ListCount = 1
            frmInventory.txtAdd.Value = "_APPEND_UI_ENTER": frmInventory.SubmitScan 1
            TestExpect "Scanner shared Enter path appends consecutively", sh.Range("A4").Value2 = "_APPEND_UI_ENTER" And TestAssetsTable().ListRows.Count = 3 And frmInventory.tabs.Pages(1).Controls("lstResults1").ListCount = 2
            TestExpect "Scanner clears input after successful scans", Len(frmInventory.txtAdd.Value) = 0
            Unload frmInventory
            Set report = ThisWorkbook.Worksheets("Reports")
            TestExpect "Pivot totals include all scanned units", report.PivotTables("PivotTable-UnitDescriptionStock").GetPivotData("Count of SERIAL").Value2 = 3
    Case Else
        Err.Raise vbObjectError + 2932, , "Unknown test case: " & caseName
    End Select
    RunCase = TestResult()
    Exit Function
Failed:
    RunCase = TestFailure(Err.Description)
End Function
