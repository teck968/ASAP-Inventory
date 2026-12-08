Attribute VB_Name = "modBinAllocation"
Option Explicit

'A bin is identified by inventory location, asset type, and positive bin number.
'Only Stock In units occupy physical inventory bins. No workbook writes occur here.
Public Function PlanBin(ByVal records As Variant, ByVal assetType As String, _
                        ByVal inventoryLocation As String, ByVal capacity As Variant, _
                        ByVal excludedRow As Long) As Object
    Dim result As Object, bins As Object, Row As Long, Number As Long
    Dim key As Variant, candidate As Long, occupancy As Long
    Set result = NewResult()
    result.Add "Bin", 0&
    result.Add "RequiresConfirmation", False
    Set PlanBin = result
    If Len(Trim$(assetType)) = 0 Or Len(Trim$(inventoryLocation)) = 0 Then
        result("Reason") = "An asset type and inventory location are required."
        Exit Function
    End If
    If Not PositiveWholeNumber(capacity) Then
        result("Reason") = "Set a positive whole-number bin capacity for " & assetType & " in Settings."
        Exit Function
    End If
    Set bins = TextDictionary()
    If IsArray(records) Then
        For Row = LBound(records, 1) To UBound(records, 1)
            If SameText(records(Row, 5), inventoryLocation) And SameText(records(Row, 3), assetType) _
               And SameText(records(Row, 6), "Stock In") Then
                If Len(Trim$(SafeText(records(Row, 4)))) > 0 Then
                    If Not PositiveWholeNumber(records(Row, 4)) Then
                        result("Reason") = "An existing " & assetType & " unit at this location has an invalid bin number."
                        Exit Function
                    End If
                    Number = CLng(records(Row, 4))
                    If Not bins.Exists(CStr(Number)) Then bins.Add CStr(Number), 0&
                    bins(CStr(Number)) = CLng(bins(CStr(Number))) + 1
                End If
            End If
        Next Row
    End If
    For Each key In bins.Keys
        occupancy = CLng(bins(key))
        If excludedRow > 0 And IsArray(records) Then
            If SameText(records(excludedRow, 5), inventoryLocation) And SameText(records(excludedRow, 3), assetType) _
               And SameText(records(excludedRow, 6), "Stock In") And SameText(records(excludedRow, 4), key) Then
                occupancy = occupancy - 1
            End If
        End If
        If occupancy < CDbl(capacity) Then
            Number = CLng(key)
            If candidate = 0 Or Number < candidate Then candidate = Number
        End If
    Next key
    'Occupied bins take precedence over gaps, even when the gap number is lower.
    If candidate = 0 Then
        candidate = 1
        Do While bins.Exists(CStr(candidate))
            If candidate = 2147483647 Then
                result("Reason") = "No unused positive bin number is available."
                Exit Function
            End If
            candidate = candidate + 1
        Loop
        result("RequiresConfirmation") = True
    End If
    result("Success") = True
    result("Bin") = candidate
End Function

Public Function PositiveWholeNumber(ByVal item As Variant) As Boolean
    On Error GoTo Invalid
    If IsError(item) Or IsNull(item) Or IsEmpty(item) Then Exit Function
    If VarType(item) = vbBoolean Then Exit Function
    If Len(Trim$(CStr(item))) = 0 Or Not IsNumeric(item) Then Exit Function
    If CDbl(item) < 1 Or CDbl(item) > 2147483647# Then Exit Function
    PositiveWholeNumber = (CDbl(item) = Fix(CDbl(item)))
Invalid:
End Function

Public Function SafeText(ByVal item As Variant) As String
    If IsError(item) Then
        SafeText = CStr(item)
    ElseIf Not IsNull(item) And Not IsEmpty(item) Then
        SafeText = CStr(item)
    End If
End Function

Public Function SameText(ByVal first As Variant, ByVal second As Variant) As Boolean
    If IsError(first) Or IsError(second) Then Exit Function
    SameText = (StrComp(Trim$(SafeText(first)), Trim$(SafeText(second)), vbTextCompare) = 0)
End Function

Public Function TextDictionary() As Object
    Set TextDictionary = CreateObject("Scripting.Dictionary")
    TextDictionary.CompareMode = vbTextCompare
End Function

Public Function NewResult() As Object
    Set NewResult = TextDictionary()
    NewResult.Add "Success", False
    NewResult.Add "Reason", vbNullString
End Function


