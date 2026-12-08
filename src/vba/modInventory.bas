Attribute VB_Name = "modInventory"
Option Explicit

Public Function PrepareScan(ByVal action As String, ByVal serial As String, _
                            Optional ByVal assetType As String = "", Optional ByVal location As String = "", _
                            Optional ByVal automaticBin As Boolean = False) As Object
    Dim result As Object, records As Variant, Row As Long, found As Long, matches As Long
    Dim entries As Object, capacities As Object, allocation As Object, needsBin As Boolean
    Set result = NewResult(): Set PrepareScan = result
    result.Add "Action", action: result.Add "Serial", Trim$(serial)
    result.Add "AssetType", Trim$(assetType): result.Add "Location", Trim$(location)
    result.Add "AutomaticBin", automaticBin: result.Add "Row", 0&
    result.Add "Bin", 0&: result.Add "RequiresConfirmation", False
    On Error GoTo Failed
    serial = Trim$(serial)
    If Len(serial) = 0 Then Err.Raise vbObjectError + 2300, , "Scan a serial number."
    If InStr(serial, vbCr) Or InStr(serial, vbLf) Or InStr(serial, vbTab) Then Err.Raise vbObjectError + 2301, , "The scan contains unexpected control characters."
    If Len(serial) > 255 Then Err.Raise vbObjectError + 2302, , "The serial number is too long."
    If action <> "Find Units" And action <> "Add Units" And action <> "Check In Units" _
       And action <> "Check Out Units" And action <> "Assign Bins" Then Err.Raise vbObjectError + 2303, , "Unknown inventory operation."
    records = AssetRecords()
    If IsArray(records) Then
        For Row = LBound(records, 1) To UBound(records, 1)
            If SameText(records(Row, 1), serial) Then found = Row: matches = matches + 1
        Next Row
    End If
    If action = "Add Units" Then
        If matches > 0 Then Err.Raise vbObjectError + 2304, , "This serial number already exists."
        Set capacities = InventoryTypes()
        If Not capacities.Exists(Trim$(assetType)) Then Err.Raise vbObjectError + 2305, , "Select a valid asset type from Settings."
        result("AssetType") = CanonicalType(capacities, Trim$(assetType))
        needsBin = automaticBin
    Else
        If matches = 0 Then Err.Raise vbObjectError + 2306, , "Serial number not found."
        If matches > 1 Then Err.Raise vbObjectError + 2307, , "Duplicate asset records exist for this serial number. Correct them before processing."
        result("Row") = found
        result("Serial") = SafeText(records(found, 1))
        result("AssetType") = Trim$(SafeText(records(found, 3)))
        If action = "Find Units" Then
            result("Location") = SafeText(records(found, 5))
            result("Bin") = SafeText(records(found, 4))
            result("Success") = True
            Exit Function
        End If
        If action = "Check In Units" Then
            If Not SameText(records(found, 6), "Stock Out") Then Err.Raise vbObjectError + 2308, , "Only Stock Out units can be checked in."
            needsBin = True
        Else
            If Not SameText(records(found, 6), "Stock In") Then Err.Raise vbObjectError + 2309, , "This unit must currently be Stock In."
        End If
        If action = "Assign Bins" Then
            result("Location") = Trim$(SafeText(records(found, 5)))
            needsBin = True
        End If
    End If
    If action = "Check Out Units" Then Set entries = DestinationLocations() Else Set entries = InventoryLocations()
    If Not entries.Exists(result("Location")) Then Err.Raise vbObjectError + 2310, , "Select a valid location for this operation."
    result("Location") = entries(result("Location"))
    If needsBin Then
        Set capacities = InventoryTypes()
        If Not capacities.Exists(result("AssetType")) Then Err.Raise vbObjectError + 2311, , "No capacity setting exists for this asset type."
        Set allocation = PlanBin(records, result("AssetType"), result("Location"), capacities(result("AssetType")), found)
        If Not allocation("Success") Then Err.Raise vbObjectError + 2312, , allocation("Reason")
        result("Bin") = allocation("Bin")
        result("RequiresConfirmation") = allocation("RequiresConfirmation")
    End If
    result("Success") = True
    Exit Function
Failed:
    result("Success") = False: result("Reason") = Err.Description
End Function

Private Function CanonicalType(ByVal entries As Object, ByVal Text As String) As String
    Dim key As Variant
    For Each key In entries.Keys
        If SameText(key, Text) Then CanonicalType = CStr(key): Exit Function
    Next key
End Function

Public Function CommitScan(ByVal plan As Object, ByVal newBinConfirmed As Boolean) As Object
    Dim result As Object, current As Object, Sh As Worksheet, table As ListObject, asset As Range
    Dim added As ListRow, previous As Variant, previousFormatting As Variant, state As Variant, oldEvents As Boolean
    Dim startLog As Long, changed As Boolean, wasEmpty As Boolean, ErrorMessage As String, transaction As String
    Set result = NewResult(): Set CommitScan = result
    On Error GoTo Failed
    If Not plan("Success") Then result("Reason") = plan("Reason"): Exit Function
    If plan("RequiresConfirmation") And Not newBinConfirmed Then
        result("Reason") = "New bin creation declined. No inventory records changed."
        Exit Function
    End If
    Set current = PrepareScan(plan("Action"), plan("Serial"), plan("AssetType"), plan("Location"), plan("AutomaticBin"))
    If Not current("Success") Then result("Reason") = current("Reason"): Exit Function
    If Not SameText(current("Bin"), plan("Bin")) Or current("RequiresConfirmation") <> plan("RequiresConfirmation") _
       Or Not SameText(current("AssetType"), plan("AssetType")) Or Not SameText(current("Location"), plan("Location")) Then
        result("Reason") = "Inventory or settings changed while confirming. Scan the unit again."
        Exit Function
    End If
    Set Sh = ThisWorkbook.Worksheets("Assets")
    Set table = Sh.ListObjects("Assets")
    If current("Action") = "Find Units" Then
        If Sh.FilterMode Then Sh.ShowAllData
        Application.GoTo table.DataBodyRange.Rows(current("Row")), True
        current("Reason") = "Found " & current("Serial") & " at " & current("Location") & "."
        Set CommitScan = current
        Exit Function
    End If
    If Not AuditReady() Then Err.Raise vbObjectError + 2313, , "Change logging is not initialized. Reopen this workbook."
    transaction = TransactionId(): startLog = LogLastRow()
    state = ReadProtection(Sh): oldEvents = Application.EnableEvents
    InventoryBusy = True: Application.EnableEvents = False
    Sh.Unprotect Password:=""
    If current("Action") = "Add Units" Then
        Set asset = EmptyTrailingAssetRow(table)
        If asset Is Nothing Then
            wasEmpty = (table.ListRows.Count = 0)
            Set added = table.ListRows.Add(AlwaysInsert:=False)
            Set asset = added.Range
            changed = True
            'An empty table can materialize its insertion row as well as the
            'requested row. Remove only those extra new rows before formulas fill.
            If wasEmpty Then
                If added.index <> 1 Then Err.Raise vbObjectError + 2315, , "The first asset row could not be created."
                Do While table.ListRows.Count > 1
                    table.ListRows(2).Delete
                Loop
            End If
        Else
            previous = asset.Formula2
            previousFormatting = AssetRowFormatting(asset)
        End If
        changed = True
        FormatAddedAsset asset, table
        asset.Cells(1, 1).NumberFormat = "@"
        asset.Cells(1, 1).Value2 = current("Serial")
        asset.Cells(1, 2).NumberFormat = "General"
        asset.Cells(1, 2).Formula2 = "=A" & asset.Row
        'Excel may adopt the serial cell's Text format when assigning a reference.
        asset.Cells(1, 2).NumberFormat = "General"
        asset.Cells(1, 2).Calculate
        If Not asset.Cells(1, 2).HasFormula Or SafeText(asset.Cells(1, 2).Value2) <> current("Serial") Then _
            Err.Raise vbObjectError + 2314, , "The barcode formula could not be calculated."
        asset.Cells(1, 3).Value2 = current("AssetType")
        asset.Cells(1, 6).Value2 = "Stock In"
    Else
        Set asset = table.DataBodyRange.Rows(current("Row"))
        previous = asset.Formula2
        changed = True
    End If
    If current("Action") <> "Assign Bins" Then asset.Cells(1, 5).Value2 = current("Location")
    If current("Action") = "Check Out Units" Then
        asset.Cells(1, 4).ClearContents
        asset.Cells(1, 6).Value2 = "Stock Out"
    Else
        If CLng(current("Bin")) > 0 Then asset.Cells(1, 4).Value2 = current("Bin") Else asset.Cells(1, 4).ClearContents
        If current("Action") = "Check In Units" Then asset.Cells(1, 6).Value2 = "Stock In"
    End If
    AuditCapture Sh, current("Action"), transaction
    refresh_pivot_tables
    RestoreProtection Sh, state
    Application.EnableEvents = oldEvents: InventoryBusy = False
    current("Reason") = current("Serial") & " processed successfully."
    If CLng(current("Bin")) > 0 Then current("Reason") = current("Serial") & " - store in " & current("AssetType") & " bin " & current("Bin") & " at " & current("Location") & "."
    current("Transaction") = transaction
    Set CommitScan = current
    Exit Function
Failed:
    ErrorMessage = Err.Description
    On Error Resume Next
    If changed Then
        If Not added Is Nothing Then
            added.Delete
        Else
            asset.Formula2 = previous
            If Not IsEmpty(previousFormatting) Then RestoreAssetRowFormatting asset, previousFormatting
        End If
        With ThisWorkbook.Worksheets("Change Log")
            If LogLastRow() > startLog Then .Range(.Cells(startLog + 1, 1), .Cells(LogLastRow(), 12)).ClearContents
        End With
        AuditResetSheet Sh
        refresh_pivot_tables
    End If
    If Not IsEmpty(state) Then RestoreProtection Sh, state
    If changed Or InventoryBusy Then Application.EnableEvents = oldEvents
    InventoryBusy = False
    On Error GoTo 0
    result("Reason") = "Operation rejected: " & ErrorMessage
End Function

Private Function EmptyTrailingAssetRow(ByVal table As ListObject) As Range
    Dim rowContents As Variant, Row As Long, col As Long
    If table.DataBodyRange Is Nothing Then Exit Function
    'Formula text counts as content even when its calculated value is empty.
    'Only reuse rows after the last occupied row; leave interior gaps alone.
    rowContents = table.DataBodyRange.Formula2
    For Row = UBound(rowContents, 1) To LBound(rowContents, 1) Step -1
        For col = LBound(rowContents, 2) To UBound(rowContents, 2)
            If IsError(rowContents(Row, col)) Or Len(SafeText(rowContents(Row, col))) > 0 Then
                If Row < UBound(rowContents, 1) Then Set EmptyTrailingAssetRow = table.ListRows(Row + 1).Range
                Exit Function
            End If
        Next col
    Next Row
    Set EmptyTrailingAssetRow = table.ListRows(1).Range
End Function

Private Function AssetRowFormatting(ByVal asset As Range) As Variant
    Dim formats() As Variant, col As Long
    ReDim formats(1 To asset.Columns.Count, 1 To 5)
    For col = 1 To asset.Columns.Count
        With asset.Cells(1, col)
            formats(col, 1) = .NumberFormat
            formats(col, 2) = .Font.Name
            formats(col, 3) = .Font.Size
            formats(col, 4) = .HorizontalAlignment
            formats(col, 5) = .VerticalAlignment
        End With
    Next col
    AssetRowFormatting = formats
End Function

Private Sub RestoreAssetRowFormatting(ByVal asset As Range, ByVal formats As Variant)
    Dim col As Long
    For col = 1 To asset.Columns.Count
        With asset.Cells(1, col)
            .NumberFormat = formats(col, 1)
            .Font.Name = formats(col, 2)
            .Font.Size = formats(col, 3)
            .HorizontalAlignment = formats(col, 4)
            .VerticalAlignment = formats(col, 5)
        End With
    Next col
End Sub

Private Sub FormatAddedAsset(ByVal asset As Range, ByVal table As ListObject)
    Dim template As Range, col As Long
    Set template = table.DataBodyRange.Rows(1)
    For col = 1 To table.ListColumns.Count
        With asset.Cells(1, col)
            .NumberFormat = template.Cells(1, col).NumberFormat
            .Font.Name = template.Cells(1, col).Font.Name
            .Font.Size = template.Cells(1, col).Font.Size
            .HorizontalAlignment = template.Cells(1, col).HorizontalAlignment
            .VerticalAlignment = template.Cells(1, col).VerticalAlignment
        End With
    Next col
End Sub

Public Sub ShowInventory()
    If Not AuditReady() Then InitializeInventory
    If frmInventory.Visible Then frmInventory.Hide
    frmInventory.Show vbModeless
End Sub

