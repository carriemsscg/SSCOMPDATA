Attribute VB_Name = "pullRSF"
Function getRSF(ByVal d As Variant, ByVal stype As String) As Long
    Dim wsMeasure As Worksheet
    Dim lastrow As Long
    Dim use As Variant
    Dim trad() As Variant
    Dim rv() As Variant
    Dim totalRSF As Long
    Dim f As Long
    Dim wsTypes As Worksheet
    
    Set wsTypes = ThisWorkbook.Sheets("Unit Types")
    
    lastrow = wsTypes.Cells(wsTypes.Rows.count, "B").End(xlUp).row 'find end of traditional storage list
    ReDim trad(1 To lastrow)
    For i = 2 To lastrow
        trad(i - 1) = wsTypes.Cells(i, "B").Value
    Next i
    
    lastrow = wsTypes.Cells(wsTypes.Rows.count, "C").End(xlUp).row 'find end of RV storage list
    ReDim rv(1 To lastrow)
    For i = 2 To lastrow
        rv(i - 1) = wsTypes.Cells(i, "C").Value
    Next i
    
    totalRSF = 0
    
    If stype = "trad" Then
            use = trad
    ElseIf stype = "rv" Then
       use = rv
    Else
        Debug.Print "Invalid type"
        Exit Function
    End If
    
    'Convert d to its value if its a Range
    If TypeName(d) = "range" Then d = d.Value
    
    Set wsMeasure = ThisWorkbook.Sheets("Measure")
    
    lastrow = wsMeasure.Cells(wsMeasure.Rows.count, "C").End(xlUp).row
    
    For f = 2 To lastrow
        
        If wsMeasure.Cells(f, "A").Value = d Then
            If IsInArray(wsMeasure.Cells(f, "B").Value, use) Then 'check if trad or rv
                
                totalRSF = totalRSF + wsMeasure.Cells(f, "E").Value 'add the RSF if the type is right
            
            End If
        End If
    Next f
    
    getRSF = totalRSF
    
End Function
Public Function IsInArray(find As String, arr As Variant) As Boolean
    Dim i
    For i = LBound(arr) To UBound(arr)
        If arr(i) = find Then
            IsInArray = True
            Exit Function
        End If
    Next i
    IsInArray = False
End Function

'Sub testgetRSF()
'    Dim result As Long
'    Dim d As range
'
'    Set d = ThisWorkbook.Sheets("Comps").range("A2")
'
'    result = getRSF(d, "trad")
'
'    MsgBox "total RSF: " & result
'End Sub
