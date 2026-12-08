Attribute VB_Name = "modInventorySetup"
Option Explicit

Public Sub BindInventoryButton()
    With ThisWorkbook.Worksheets("Assets").Shapes("OpenInventory")
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!modInventory.ShowInventory"
        .TextFrame.HorizontalAlignment = xlHAlignCenter
        .TextFrame.VerticalAlignment = xlVAlignCenter
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
    End With
End Sub

