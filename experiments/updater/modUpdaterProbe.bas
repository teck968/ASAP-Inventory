Option Explicit

Private Sub AssertDestination(ByVal targetWorkbook As Workbook, ByVal expectedPath As String)
    If targetWorkbook Is ThisWorkbook Then Err.Raise vbObjectError + 3000, , "Updater must not modify its own running project."
    If Not targetWorkbook.Application Is Application Then Err.Raise vbObjectError + 3001, , "Unexpected Excel instance."
    If targetWorkbook.ReadOnly Then Err.Raise vbObjectError + 3002, , "Destination is read-only."
    If StrComp(targetWorkbook.FullName, expectedPath, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 3003, , "Unexpected destination path."
    If targetWorkbook.Name <> "Inventory-dev.xlsm" Then Err.Raise vbObjectError + 3004, , "Unexpected development destination."
End Sub

Private Sub AssertOwnedComponent(ByVal targetWorkbook As Workbook, ByVal expectedPath As String, ByVal component As Object, ByVal expectedName As String, ByVal expectedType As Long)
    AssertDestination targetWorkbook, expectedPath
    If component.Name <> expectedName Or component.Type <> expectedType Then Err.Raise vbObjectError + 3005, , "Unexpected component name or type."
    If Not component.Collection.Parent Is targetWorkbook.VBProject Then Err.Raise vbObjectError + 3006, , "Unexpected component owner."
End Sub

Private Sub DownloadFile(ByVal url As String, ByVal filePath As String)
    Dim request As Object, stream As Object
    Set request = CreateObject("WinHttp.WinHttpRequest.5.1")
    request.SetTimeouts 3000, 3000, 3000, 3000
    request.Open "GET", url, False
    request.Send
    If request.Status <> 200 Then Err.Raise vbObjectError + 3010, , "Download rejected: HTTP " & request.Status
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.Write request.ResponseBody
    stream.SaveToFile filePath, 1
    stream.Close
End Sub

Private Function ReadSource(ByVal filePath As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2: stream.Charset = "windows-1252"
    stream.Open: stream.LoadFromFile filePath
    ReadSource = stream.ReadText
    stream.Close
End Function

Public Function ApplyWorkbookUpgrade(ByVal targetPath As String, ByVal baseUrl As String, ByVal stagingPath As String) As String
    Dim targetWorkbook As Workbook, component As Object, imported As Object, fileSystem As Object
    Dim filenames As Variant, filename As Variant, documentSource As String, moduleSource As String, formSource As String
    On Error GoTo Failed
    Set targetWorkbook = Application.Workbooks(Dir$(targetPath))
    AssertDestination targetWorkbook, targetPath
    If Left$(baseUrl, 17) <> "http://127.0.0.1:" Then Err.Raise vbObjectError + 3011, , "Prototype accepts only its loopback test feed."
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    If StrComp(fileSystem.GetParentFolderName(stagingPath), ThisWorkbook.Path, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 3012, , "Staging must be inside the owned controller directory."
    If fileSystem.FolderExists(stagingPath) Then Err.Raise vbObjectError + 3013, , "Staging destination already exists."
    fileSystem.CreateFolder stagingPath
    filenames = Array("modInventorySetup.bas", "frmInventory.frm", "frmInventory.frx", "Sheet1-code.txt")
    'Download every component before making any destination edits.
    For Each filename In filenames
        DownloadFile baseUrl & "/" & filename, stagingPath & "\" & filename
    Next filename
    moduleSource = ReadSource(stagingPath & "\modInventorySetup.bas")
    formSource = ReadSource(stagingPath & "\frmInventory.frm")
    documentSource = ReadSource(stagingPath & "\Sheet1-code.txt")
    If InStr(moduleSource, "Attribute VB_Name = ""modInventorySetup""") = 0 Then Err.Raise vbObjectError + 3014, , "Unexpected module package."
    If InStr(formSource, "Attribute VB_Name = ""frmInventory""") = 0 Then Err.Raise vbObjectError + 3015, , "Unexpected form package."
    If InStr(documentSource, "Public Function UpdateProbeMarker() As String") = 0 Then Err.Raise vbObjectError + 3016, , "Unexpected document code package."

    Set component = targetWorkbook.VBProject.VBComponents("modInventorySetup")
    AssertOwnedComponent targetWorkbook, targetPath, component, "modInventorySetup", 1
    targetWorkbook.VBProject.VBComponents.Remove component
    Set component = Nothing
    AssertDestination targetWorkbook, targetPath
    Set imported = targetWorkbook.VBProject.VBComponents.Import(stagingPath & "\modInventorySetup.bas")
    AssertOwnedComponent targetWorkbook, targetPath, imported, "modInventorySetup", 1

    Set component = targetWorkbook.VBProject.VBComponents("Sheet1")
    AssertOwnedComponent targetWorkbook, targetPath, component, "Sheet1", 100
    If component.CodeModule.CountOfLines > 0 Then component.CodeModule.DeleteLines 1, component.CodeModule.CountOfLines
    AssertOwnedComponent targetWorkbook, targetPath, component, "Sheet1", 100
    component.CodeModule.AddFromString documentSource

    Set component = targetWorkbook.VBProject.VBComponents("frmInventory")
    AssertOwnedComponent targetWorkbook, targetPath, component, "frmInventory", 3
    targetWorkbook.VBProject.VBComponents.Remove component
    Set component = Nothing
    AssertDestination targetWorkbook, targetPath
    Set imported = targetWorkbook.VBProject.VBComponents.Import(stagingPath & "\frmInventory.frm")
    AssertOwnedComponent targetWorkbook, targetPath, imported, "frmInventory", 3
    ApplyWorkbookUpgrade = "APPLIED|host=" & ThisWorkbook.Name & "|target=" & targetWorkbook.Name & "|module=1|document=1|form=1"
    Exit Function
Failed:
    ApplyWorkbookUpgrade = "REJECTED|" & Err.Description
End Function
