Attribute VB_Name = "AgeData"

Function PullAgeData(ByVal wsTables As Worksheet, ByVal ws As Worksheet, ageRanges As Variant, _
                        ByVal total As Double, ByVal col As String, _
                        ByVal startRow As Long) As Variant
                        'worksheet with tables, worksheet with data, _
                        array with ranges wanting to be added, _
                        total pop value, col where the numbers to be added are(in data file), _
                        optional start row (where the bottom of the range is in the data file)
    Dim n As Integer
    Dim p As Double
    Dim i As Long
    Dim lastrow As Long
    Dim filePath As String
    Dim count(1 To 5) As Double
    Dim dataWB As Workbook

    'pull age data
    ' Specify the path to the file
'    filePath = GetPath(title:="Select Detailed Age Summary File")
'
'    Set dataWB = Workbooks.Open(filePath)
'
'    Set ws = dataWB.Sheets(1)
'
'    total = ws.range(col & (startRow - 1)).Value
'    MsgBox "total " & total
    lastrow = ws.Cells(ws.Rows.count, "B").End(xlUp).row
    
    With ws
        
'        MsgBox "ranges array " & ageRanges(1) & " " & ageRanges(2) & " " & ageRanges(3) & " " & ageRanges(4) & " " & ageRanges(5)
        
        For i = startRow To lastrow
            If i <= ageRanges(0) Then ' 14 and under
                count(1) = count(1) + .Cells(i, col).Value
    
            ElseIf i <= ageRanges(1) Then ' 15 to 24
                count(2) = count(2) + .Cells(i, col).Value
                
            ElseIf i <= ageRanges(2) Then ' 25 to 44

                count(3) = count(3) + .Cells(i, col).Value
                
            ElseIf i <= ageRanges(3) Then ' 45 to 64

                count(4) = count(4) + .Cells(i, col).Value
                
            ElseIf i <= ageRanges(4) Then ' 65+

                count(5) = count(5) + .Cells(i, col).Value
                
            Else
                Exit For
            End If
        Next i
        
        'return count array
        PullAgeData = count
        
    End With
End Function

