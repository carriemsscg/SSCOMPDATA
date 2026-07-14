Attribute VB_Name = "ConvertToPercent"
Sub ConvertAgeandWriteToTableCol(ByVal wsTables As Worksheet, ByVal count As Variant, ByVal total As Double, ByVal startRow As Integer, ByVal col As String)
        'iterates through the rows
        n = startRow ' starting row
        For Each s In count
            p = calcAgePer(s, total)
            wsTables.Cells(n, col).Value = p
            n = n + 1
        Next s
End Sub
Sub ConvertAgeandWriteToTableRow(ByVal wsTables As Worksheet, ByVal count As Variant, ByVal total As Double, ByVal startCol As String, ByVal row As Integer)
        'iterates through the columns
        
        n = Range(startCol & "1").Column ' starting column
        For Each s In count
            p = calcAgePer(s, total)
            wsTables.Cells(row, n).Value = p
            n = n + 1
        Next s
End Sub

Function calcAgePer(ByVal n As Double, ByVal total As Double) As Double

    calcAgePer = n / total

End Function
