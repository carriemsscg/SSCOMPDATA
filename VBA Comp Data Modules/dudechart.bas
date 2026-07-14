Attribute VB_Name = "dudechart"
Option Explicit
Public Sub RunDudeChart()
    Dim count(0 To 4) As Double
    Dim ws As Worksheet
    Dim i As Long
    
    Debug.Print "made filldude double"
    Set ws = ActiveSheet
    
    For i = 0 To 4
        count(i) = ws.Cells(27, 23 + i).Value
'        Debug.Print "count " & i & " " & ws.Cells(27, 22 + i).Value
    Next i
    
    Call dudechartgen(count)
End Sub
Sub dudechartgen(ByVal count As Variant)
    Dim dude As Shape, backgroundR As Shape, i As Long, newdude As Shape
    Dim ws As Worksheet
    Dim rowSize As Integer, leftPos As Integer, topPos As Integer, filldudeInt As Currency
    Dim fillDude As Currency, filldudeDec As Currency
    Dim s1 As Double, s2 As Double
    
    Set ws = ActiveSheet
    Set dude = ws.Shapes("Dude")
    
    'set parameteres
    rowSize = 10
    leftPos = 2550
    topPos = 200
    
    'create dudes for chart
    For i = LBound(count) To UBound(count)
       
        
'        Debug.Print "type of count " & i & " : " & VarType(count(i))
        fillDude = CCur(count(i) * 10)
        filldudeInt = Int(fillDude)
        filldudeDec = CCur(fillDude - filldudeInt)
        filldudeDec = Round(filldudeDec, 2)
        Debug.Print "fillDude: " & filldudeDec & " " & fillDude
        Dim r As Long
        For r = 1 To rowSize
'            dude.Copy
'            ws.Paste
            
'            Set newdude = ws.Shapes(ws.Shapes.count) ' get pasted shape
            Set newdude = dude.Duplicate
            
'            newdude.Name = "dude" & i & "," & r
            newdude.Left = leftPos
            newdude.Top = topPos
            leftPos = leftPos + 24
        
            If r <= filldudeInt Then
                newdude.Fill.ForeColor.RGB = RGB(166, 34, 38)

            ElseIf r = (filldudeInt + 1) Then
'                Debug.Print "gradient filling " & filldudeDec & " int fill dude " & Int(fillDude)

                'ensure the value is between 0 and 1 before doing the gradient
                s1 = CDbl(filldudeDec)
                s2 = CDbl(filldudeDec + 0.01)
                Debug.Print "s " & s1 & " " & s2
                'forces both positions to valid 0-1 range & guarentees 2 is greater than 1
                If s1 < 0 Then s1 = 0
                If s1 > 1 Then s1 = 1
                
                If s2 <= s1 Then s2 = s1 + 0.01
                If s2 > 1 Then s2 = 1
                
                With newdude.Fill
'                    .Gradient.Clear
'                    .ForeColor.RGB = RGB(166, 34, 38)
                    .Visible = msoTrue
                    .TwoColorGradient msoGradientVertical, 1
                    
                    .GradientStops(1).Color = RGB(166, 34, 38)
                    .GradientStops(1).position = s1
                    
                    .GradientStops(2).Color = RGB(255, 255, 255)
                    .GradientStops(2).position = s2
                    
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

'    'create background and title for chart
'    Set backgroundR = ws.Shapes.AddShape(msoShapeRectangle, 2550, 100, 300, 300)
'    backgroundR.Name = "background"
'    backgroundR.Fill.ForeColor.RGB = RGB(255, 255, 255)
'    backgroundR.Line.ForeColor.RGB = RGB(255, 255, 255)
'
'    Set titlebox = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, _
'    2550, 100, 200, 50)
'    titlebox.Name = "Title"
'
'    With titlebox.TextFrame2.TextRange
'        .Text = "Subject Market Age Range" & vbCrLf & _
'            "Cumulative data from all 3 rings"
'
'        .Font.Name = "Aptos"
'
'        .Characters(1, 26).Font.Bold = msoTrue
'        .Characters(1, 26).Font.Size = 11
'        .Characters(1, 26).Font.Fill.ForeColor.RGB = RGB(89, 89, 89)
'
''        .Characters(26, 33).Font.Italics = msoTrue
''        .Characters(26, 33).Font.Size = 8
''        .Characters(26, 33).Font.Fill.ForeColor.RGB = RGB(166, 166, 166)
''
'        .ParagraphFormat.Alignment = msoAlignCenter
'
'    End With
'
'    titlebox.TextFrame2.VerticalAnchor = msoAnchorMiddle
'
'    titlebox.Left = (backgroundR.Left + (backgroundR.Width / 2)) - (titlebox.Width / 2)
'    titlebox.Top = (backgroundR.Top + (backgroundR.Height / 2)) - (titlebox.Width / 2)
'
'    Set axisbox = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, _
'        2600, 150, 50, 50)
'    axisbox.Name = "axis"
'
'    With axisbox.TextFrame2.TextRange
'        .Text = "Age"
'        .Font.Name = "Aptos"
'        .Font.Bold = msoTrue
'        .Font.Size = 10
'        .Font.Fill.ForeColor.RGB = RGB(89, 89, 89)
'        .ParagraphFormat.Alignment = msoAlignCenter
'
'    End With
