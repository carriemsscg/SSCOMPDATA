Attribute VB_Name = "getRVtypes"
Option Explicit

Sub getRVTypes()
    Dim r As Long, i As Long, matchRow As Variant, existingVal As String, facID As Long
    Dim measureTbl As ListObject
    Dim tradTbl As ListObject, lastrow As Long
    Dim wsTypes As Worksheet
    Dim rv() As Variant
    Dim stype As String
    Dim splitVal() As String, s As Long
    
    Set wsTypes = ThisWorkbook.Sheets("Unit Types")
    Set measureTbl = ThisWorkbook.Sheets("Measure").ListObjects("tblMeasure")
    Set tradTbl = ThisWorkbook.Sheets("Study Tables").ListObjects("trad")
    
    lastrow = wsTypes.Cells(wsTypes.Rows.count, "C").End(xlUp).row 'find end of RV storage list
    ReDim rv(1 To lastrow)
    For i = 2 To lastrow
        rv(i - 1) = wsTypes.Cells(i, "C").Value
    Next i
    
    For r = 1 To measureTbl.ListRows.count
        
        stype = measureTbl.ListColumns("Unit Type").DataBodyRange(r).Value
        facID = measureTbl.ListColumns("ID").DataBodyRange(r).Value
        Debug.Print "type: " & stype
        
        If IsInArray(stype, rv) Then
            matchRow = Application.Match(facID, tradTbl.ListColumns("ID").DataBodyRange, 0)
            If Not IsError(matchRow) Then
                existingVal = tradTbl.ListColumns("RV").DataBodyRange(matchRow).Value
'                Debug.Print "existing: " & Len(existingVal) & " " & facID & " " & stype
                If Len(existingVal) > 0 Then
                    splitVal = Split(existingVal, ",")
                    For s = LBound(splitVal, 1) To UBound(splitVal, 1)
                        If StrComp(Trim(splitVal(s)), Trim(stype), vbTextCompare) = 0 Then GoTo SkipRow
                    Next s
                End If
                If Len(existingVal) > 0 Then
                    existingVal = existingVal & ", " & stype
                Else
                    existingVal = stype
                End If
                tradTbl.ListColumns("RV").DataBodyRange(matchRow).Value = existingVal
            End If
        End If
SkipRow:
    Next r
End Sub
Public Function IsInArray(find As String, arr As Variant) As Boolean
    Dim i
    For i = LBound(arr) To UBound(arr)
        If LCase(Trim(arr(i))) = LCase(Trim(find)) Then
            IsInArray = True
            Exit Function
        End If
    Next i
    IsInArray = False
End Function


