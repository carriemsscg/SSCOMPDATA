Attribute VB_Name = "getRGB"
Sub getcolor()
    Dim ws As Worksheet
    Dim wsColor As Worksheet
    Dim lastrow As Long
    Dim cellVal As Variant
    Dim t As Range, sortRange As Range
    Dim rr As Double
    Dim rg As Double
    Dim rb As Double
    Dim br As Double
    Dim bg As Double
    Dim bb As Double
    Dim offset As Double
    Dim sortObj As Object
    
    rr = 166
    rg = 34
    rb = 38
    
'    br = 4
'    bg = 79
'    bb = 136
    
    offset = 0.1
    
    Set ws = ThisWorkbook.Sheets("Study Tables")
    Set wsColor = ThisWorkbook.Sheets("Color Codes")
    Set wsComps = ThisWorkbook.Sheets("Comps")
    
    lastrow = wsComps.Cells(wsComps.Rows.count, "C").End(xlUp).row
    
    For i = 2 To lastrow
        If ws.Cells(i + 1, "C").Value = "Total" Then
            Exit For
        End If
        
        wsColor.Cells(i, "A").Value = ws.Cells(i + 1, "B").Value
'        wsColor.Cells(destrow, "C").Value = ThisWorkbook.Sheets("Comps").Cells(i, "F").Value
        wsColor.Cells(i, "B").Value = ws.Cells(i + 1, "C").Value
        wsColor.Cells(i, "D").Value = ws.Cells(i + 1, "H").Value
        If Not IsEmpty(ws.Cells(i + 1, "D")) Then
            wsColor.Cells(i, "E").Value = ws.Cells(2, "D").Value
            wsColor.Cells(i, "C").Value = ws.Cells(i + 1, "D").Value
        ElseIf Not IsEmpty(ws.Cells(i + 1, "E")) Then
            wsColor.Cells(i, "E").Value = ws.Cells(2, "E").Value
            wsColor.Cells(i, "C").Value = ws.Cells(i + 1, "E").Value
        ElseIf Not IsEmpty(ws.Cells(i + 1, "F")) Then
            wsColor.Cells(i, "E").Value = ws.Cells(2, "F").Value
            wsColor.Cells(i, "C").Value = ws.Cells(i + 1, "F").Value
        End If
    Next i
    
    lastrow = wsComps.Cells(wsComps.Rows.count, "C").End(xlUp).row + 1
    
    For i = 2 To lastrow

        If wsColor.Cells(i, "E").Value = ws.Cells(2, "D").Value Then
            wsColor.Cells(i, "F").Value = rr
            wsColor.Cells(i, "G").Value = rg
            wsColor.Cells(i, "H").Value = rb
        ElseIf wsColor.Cells(i, "E").Value = ws.Cells(2, "E").Value Then
            offset = 0.5
            wsColor.Cells(i, "F").Value = rr + (255 - rr) * offset
            wsColor.Cells(i, "G").Value = rg + (255 - rg) * offset
            wsColor.Cells(i, "H").Value = rb + (255 - rb) * offset
        ElseIf wsColor.Cells(i, "E").Value = ws.Cells(2, "F").Value Then
            offset = 0.8
            wsColor.Cells(i, "F").Value = rr + (255 - rr) * offset
            wsColor.Cells(i, "G").Value = rg + (255 - rg) * offset
            wsColor.Cells(i, "H").Value = rb + (255 - rb) * offset
    End If

    Next i
End Sub
