Attribute VB_Name = "supplyTbl"
Option Explicit

Sub PullFacilityDatatoTable()
    Dim wb As Workbook
    Dim wsComps As Worksheet, wsMeasure As Worksheet
    Dim wsTables As Worksheet, ws As Worksheet
    Dim tradTbl As ListObject, rvTbl As ListObject, compTbl As ListObject
    Dim topMile As Long, midMile As Long, botMile As Long
    Dim topMileS As String, midMileS As String, botMileS As String
    Dim parts() As String
    Dim i As Long, lastrow As Long, destrow
    Dim distance As Double, newRow As ListRow
    
    Set wb = ThisWorkbook
    
    Set wsTables = ThisWorkbook.Sheets("Study Tables")
    Set tradTbl = wsTables.ListObjects("trad")
'    Set rvTbl = wsTables.ListObjects("rv")
    
    Set wsComps = ThisWorkbook.Sheets("Comps")
    Set compTbl = wsComps.ListObjects("compsTbl")
    
    Set wsMeasure = ThisWorkbook.Sheets("Measure")
    
    topMileS = tradTbl.HeaderRowRange(1, 5).Value 'where to get the largest mile radius
    midMileS = tradTbl.HeaderRowRange(1, 4).Value 'where to get the mid mile radius
    botMileS = tradTbl.HeaderRowRange(1, 3).Value 'where to get the bottom mile radius
    
    parts = Split(topMileS, "-")
    topMile = Val(parts(0))
    
    parts = Split(midMileS, "-")
    midMile = Val(parts(0))
    
    parts = Split(botMileS, "-")
    botMile = Val(parts(0))
    
    lastrow = compTbl.ListRows.count
'    Debug.Print topMile & midMile & botMile & " " & lastrow
    Application.CalculateFull
    
    If Not tradTbl.DataBodyRange Is Nothing Then tradTbl.DataBodyRange.Delete
    
    For i = 1 To lastrow
        
        If Not compTbl.ListRows(i).Range.EntireRow.Hidden Then
            distance = CDbl(compTbl.ListColumns("Distance").DataBodyRange(i).Value)
'            Debug.Print "Not Hidden: " & i & " top " & topMile
            If distance <= topMile _
                And compTbl.ListColumns("ID").DataBodyRange(i).Value <> "Outside Market" _
                And compTbl.ListColumns("ID").DataBodyRange(i).Value <> "Proposed Developments" Then

                Set newRow = tradTbl.ListRows.Add
                
'                Debug.Print "newRow.Index: "; newRow.Index
'                Debug.Print "total rows: "; tradTbl.ListRows.count
'
'                Debug.Print "distance: " & distance
                
                With newRow
                    .Range(tradTbl.ListColumns("ID").Index).Value = compTbl.ListColumns("ID").DataBodyRange(i).Value
                    .Range(tradTbl.ListColumns("Facility Name").Index).Value = compTbl.ListColumns("Facility Name").DataBodyRange(i).Value
            
                Select Case distance
                    Case Is < botMile
                        tradTbl.ListColumns(3).DataBodyRange(newRow.Index).Value = compTbl.ListColumns("Total RSF (Trad)").DataBodyRange(i).Value
'                        Debug.Print "1 mile: " & i
'                        Debug.Print tradTbl.ListColumns(3).name
                    Case Is < midMile
                        tradTbl.ListColumns(4).DataBodyRange(newRow.Index).Value = compTbl.ListColumns("Total RSF (Trad)").DataBodyRange(i).Value
'                        Debug.Print "3 mile: " & i
'                        Debug.Print tradTbl.ListColumns(4).name
                    Case Is < topMile
                        tradTbl.ListColumns(5).DataBodyRange(newRow.Index).Value = compTbl.ListColumns("Total RSF (Trad)").DataBodyRange(i).Value
'                        Debug.Print "5 mile: " & i
'                        Debug.Print tradTbl.ListColumns(5).name
                End Select
                End With
            End If
        End If
    Next i
    
    getRVTypes tradTbl
    
    'Font color
    tradTbl.DataBodyRange.Font.Color = RGB(147, 53, 51)
    tradTbl.DataBodyRange.Font.Bold = True
        
    ' Center the text both horizontally and vertically
    tradTbl.Range.HorizontalAlignment = xlCenter
    tradTbl.Range.VerticalAlignment = xlCenter
    
'    rvTbl.Range.HorizontalAlignment = xlCenter
'    rvTbl.Range.VerticalAlignment = xlCenter
'    tradTbl.ListRows(tradTbl.ListRows.count).Delete
End Sub

