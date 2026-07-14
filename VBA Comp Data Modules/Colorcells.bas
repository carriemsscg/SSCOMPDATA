Attribute VB_Name = "Colorcells"
Sub ColorMyCells()

Dim lastrow As Integer
Dim wsTable As Worksheet
Dim ws As Worksheet

On Error Resume Next
Application.DisplayAlerts = False
Set ws = ThisWorkbook.Sheets("Color Codes")

Dim colNum As Integer
colNum = ActiveCell.Column
lastrow = ws.Cells(ws.Rows.count, "A").End(xlUp).row

On Error GoTo 0
Application.DisplayAlerts = True
If lastrow = 0 Then
Exit Sub
Else
   Dim i As Integer
   For i = 2 To lastrow
      ws.Cells(i, colNum + 3).Interior.Color = RGB(ws.Cells(i, colNum), ws.Cells(i, colNum + 1), ws.Cells(i, colNum + 2))
   Next i
End If
End Sub


