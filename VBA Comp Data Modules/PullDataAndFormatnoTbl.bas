Attribute VB_Name = "PullDataAndFormatnoTbl"
Sub PullFacilityDatatoTablenoTbl()
    Dim wb As Workbook
    Dim wsComps As Worksheet, wsMeasure As Worksheet
    Dim wsTable As Worksheet, ws As Worksheet
    Dim totalRow As Integer
    Dim fillCount As Integer
    Dim topMile As Long, midMile As Long, botMile As Long
    Dim topMileS As String, midMileS As String, botMileS As String
    Dim parts() As String
    Dim i As Long, destrow As Long
    Dim distance As Double
    
    Set wb = ThisWorkbook
    
    Set wsTables = ThisWorkbook.Sheets("Study Tables")
    
    Set wsComps = ThisWorkbook.Sheets("Comps")
    
    Set wsMeasure = ThisWorkbook.Sheets("Measure")
    
    fillCount = 3 'where to start the red row
    topMileS = wsTables.Range("F2").Value 'where to get the largest mile radius
    midMileS = wsTables.Range("E2").Value 'where to get the mid mile radius
    botMileS = wsTables.Range("D2").Value 'where to get the bottom mile radius
    
    parts = Split(topMileS, "-")
    topMile = Val(parts(0))
    
    parts = Split(midMileS, "-")
    midMile = Val(parts(0))
    
    parts = Split(botMileS, "-")
    botMile = Val(parts(0))
    
    lastrow = wsComps.Cells(wsTables.Rows.count, "B").End(xlUp).row
    
    wsTables.Range("A1:G50").ClearFormats
    
    'Create Heading for table
    Set Rng = wsTables.Range("B2:G2")
    
    wsTables.Cells.Range("B2").Value = "ID"
    wsTables.Cells.Range("C2").Value = "Subject Property"
    wsTables.Cells.Range("G2").Value = "RV"
    
    'Format top row of table
    With Rng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Color = RGB(166, 34, 38)
        .Weight = xlMedium
    End With
    
    With Rng.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(166, 34, 38)
        .Weight = xlMedium
    End With
    
    Rng.HorizontalAlignment = xlCenter
    Rng.VerticalAlignment = xlCenter
    
    Rng.Font.Color = RGB(147, 53, 51)
    Rng.Font.Bold = True
    
    Application.CalculateFull
    
    destrow = 3
    
    For i = 2 To lastrow
        
        If wsComps.Rows(i).EntireRow.Hidden Then
            'skip hidden rows
            GoTo SkipRow
        End If
            
        distance = CDbl(wsComps.Cells(i, "E").Value)
'        Debug.Print "i: " & i & " id: " & wsComps.Cells(i, "A").Value & " RSF: " & wsComps.Cells(i, "F").Value
        
        If distance > topMile Or wsComps.Cells(i, "A").Value = "Outside Market" Or wsComps.Cells(i, "A").Value = "Proposed Developments" Then
'            MsgBox "Distance of: " & wsComps.Cells(i, "E").Value & "is greater than: " & topMile
            Exit For
            
        Else
'            MsgBox "i: " & i & wsComps.Cells(i, "B").Value
            wsTables.Cells(destrow, "C").Value = wsComps.Cells(i, "B").Value
            wsTables.Cells(destrow, "B").Value = wsComps.Cells(i, "A").Value
            wsTables.Cells(destrow, "C").HorizontalAlignment = xlCenter
            wsTables.Cells(destrow, "B").HorizontalAlignment = xlCenter
            
'            Debug.Print "distance: " & distance
           Select Case distance
           
           Case Is < botMile
                wsTables.Cells(destrow, "D").Value = wsComps.Cells(i, "F").Value
                wsTables.Cells(destrow, "D").HorizontalAlignment = xlCenter
'                wsTables.Cells(i + 1, "D").NumberFormat = Format("#,###", "Standard")
           Case Is < midMile
                wsTables.Cells(destrow, "E").Value = wsComps.Cells(i, "F").Value
                wsTables.Cells(destrow, "E").HorizontalAlignment = xlCenter
'                wsTables.Cells(i + 1, "E").NumberFormat = Format("#,###", "Standard")
           Case Is < topMile
                wsTables.Cells(destrow, "F").Value = wsComps.Cells(i, "F").Value
                wsTables.Cells(destrow, "F").HorizontalAlignment = xlCenter
'                wsTables.Cells(i + 1, "F").NumberFormat = Format("#,###", "Standard")
'                Debug.Print "pasting to: " & i + 1
           End Select
           'Highlighting alternate rows
            If destrow = fillCount Then
                wsTables.Range("B" & destrow & ":G" & destrow).Interior.Color = RGB(238, 210, 209)
                fillCount = fillCount + 2
            End If
        End If
        
        If IsNumeric(wsComps.Cells(i, "G").Value) And wsComps.Cells(i, "G").Value > 0 Then
            wsTables.Cells(destrow, "G").Value = "Yes"
            wsTables.Cells(destrow, "G").HorizontalAlignment = xlCenter
        End If
        
        destrow = destrow + 1 'skip row in destination if there is a hidden row
SkipRow:
        Next i
        
        ' Set "Total" in column C
        wsTables.Cells(destrow, "C").Value = "Total"
        Set Rng = wsTables.Range("B" & destrow & ":C" & destrow)
'            Rng.Merge

        ' Center the text both horizontally and vertically
        Rng.HorizontalAlignment = xlCenter
        Rng.VerticalAlignment = xlCenter
        
        'Font color
        Rng.Font.Color = RGB(147, 53, 51)
        Rng.Font.Bold = True

        Set Rng = wsTables.Range("B" & destrow & ":G" & destrow)

        With Rng.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Color = RGB(166, 34, 38)
        .Weight = xlMedium
        End With
        
        With Rng.Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Color = RGB(166, 34, 38)
            .Weight = xlMedium
        End With
        
        lastrow = wsTables.Cells(wsTables.Rows.count, "C").End(xlUp).row
        Set Rng = wsTables.Range("B2:G" & lastrow)
        Rng.Font.Color = RGB(147, 53, 51)
        Rng.Font.Bold = True
        Rng.Font.name = "Times New Roman"
        Rng.Font.Size = 11
        Set Rng = wsTables.Range("D2:G" & lastrow)
        Rng.NumberFormat = Format("#,###", "Standard")
        ' Center the text both horizontally and vertically
        Rng.HorizontalAlignment = xlCenter
        Rng.VerticalAlignment = xlCenter

End Sub
