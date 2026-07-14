Attribute VB_Name = "sscgdudes"
Sub dudechartgenSSCG(ByVal count As Variant)
    Dim dude As Shape, backgroundR As Shape
    Dim ws As Worksheet
    Dim rowSize As Integer, leftPos As Integer, topPos As Integer, filldudeInt
    Dim fillDude As Double, filldudeDec As Double
    
    Set ws = ActiveSheet
    Set dude = ws.Shapes("sscgDude")
    
    'set parameteres
    rowSize = 10
    leftPos = 2550
    topPos = 200
    
    'create dudes for chart
    For i = LBound(count) To UBound(count)
        fillDude = count(i) / 10
        
        filldudeInt = Int(fillDude)
        filldudeDec = WorksheetFunction.Round(fillDude - Int(fillDude), 2)
        Debug.Print "fillDude: " & filldudeDec
        
        For r = 1 To rowSize
'            dude.Copy
'            ws.Paste
            
            Set newdude = dude.Duplicate ' get pasted shape
            
'            newdude.Name = "dude" & i & "," & r
            newdude.Left = leftPos
            newdude.Top = topPos
            leftPos = leftPos + 24
        
            If r <= filldudeInt Then
                newdude.Fill.ForeColor.RGB = RGB(4, 79, 136)

            ElseIf r = (filldudeInt + 1) Then
'                Debug.Print "gradient filling " & filldudeDec & " int fill dude " & Int(fillDude)
                With newdude.Fill
'                    .Gradient.Clear
'                    .ForeColor.RGB = RGB(4, 79, 136)
                    .Visible = msoTrue
                    .TwoColorGradient msoGradientVertical, 1
                    
                    .GradientStops(1).Color = RGB(4, 79, 136)
                    .GradientStops(1).position = filldudeDec
                    
                    .GradientStops(2).Color = RGB(255, 255, 255)
                    .GradientStops(2).position = filldudeDec + 0.01
                    
                End With
            Else
                newdude.Fill.ForeColor.RGB = RGB(255, 255, 255)
            End If
            
'            Debug.Print "left: " & leftPos & " top: " & topPos
            
        Next r
        topPos = topPos + 45
        leftPos = 2550
      Next i
      
'Height:0.59
'Width:0.39
End Sub
