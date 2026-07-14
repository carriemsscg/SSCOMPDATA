Attribute VB_Name = "AddMeasure"
Sub facilityMeasure(Optional ByVal ws As Worksheet)
    Dim wb As Workbook
    Dim lastrow As Long
    
    If ws Is Nothing Then
        Dim filePath As String
        
        filePath = GetPath(title:="Select TractIQ Facility File", initialPath:=Application.ThisWorkbook.Path)
        If filePath = "" Then Exit Sub
        
        Set wb = Workbooks.Open(filePath)
        
        If wb.Worksheets.count < 3 Then
            MsgBox "Selected workbook does not have 3 worksheets/radius rings"
            sheetUse = Application.InputBox( _
                Prompt:="Enter how many radius rings using:", _
                title:="Sheet Input", _
                Default:="1", Type:=1) 'user must enter a number
            If sheetUse = False Then Exit Sub
        End If
        Set ws = wb.Worksheets(3)
    End If
        
    MsgBox "Using " & ws.name & " for facility measurements"
    
    lastCol = ws.Cells(1, Columns.count).End(xlToLeft).Column
    lastrow = ws.Cells(Rows.count, 1).End(xlUp).row
'    On Error GoTo ErrHandler
    Set climate = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).find("Has Climate Control", LookAt:=xlWhole)
    Set driveUp = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).find("Rentable Drive-up Square Footage", LookAt:=xlWhole)
    Set indoor = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).find("Rentable Indoor Square Footage", LookAt:=xlWhole)
    Set stories = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).find("Stories", LookAt:=xlWhole)
'    If climate Is Nothing Or driveUp Is Nothing Or indoor Is Nothing Or stories Is Nothing Then
'        Err.Raise vbObjectError + 1, , "Missing required columns"
'    End If
    
    Dim offset As Long, i As Long, wsMeasure As Worksheet, wsComps As Worksheet, tbl As ListObject
    Set wsMeasure = ThisWorkbook.Sheets("Measure")
    Set wsComps = ThisWorkbook.Sheets("Comps")
    Set tbl = wsMeasure.ListObjects("tblMeasure")
    Debug.Print wsMeasure.ListObjects.count
    
    For i = 2 To lastrow
    
        ' ---- Drive-Up row ----
        Set newRow = tbl.ListRows.Add
        
        With newRow
            ' Formula for ID (VLOOKUP)
            .Range(1, tbl.ListColumns("ID").Index).Formula = _
                "=VLOOKUP('Comps'!" & wsComps.Cells(i, 1).address(False, False) & ",'Comps'!A:G,1,FALSE)"
            
            .Range(1, tbl.ListColumns("Unit Type").Index).Value = "Drive-Up"
            .Range(1, tbl.ListColumns("SF").Index).Value = ws.Cells(i, driveUp.Column).Value
            .Range(1, tbl.ListColumns("Floors").Index).Value = 1
            
'            ' Copy previous column 5 if blank
'            If .Range(1, tbl.ListColumns("SomeOtherColumn").Index).Value = "" Then
'                .Range(1, tbl.ListColumns("SomeOtherColumn").Index).Value = _
'                    tbl.DataBodyRange(tbl.ListRows.count - 1, tbl.ListColumns("SomeOtherColumn").Index).Value
'            End If
        End With
        
        ' ----- Interior / Temp-Controlled row -----
        Set newRow = tbl.ListRows.Add
        
        With newRow
            .Range(1, tbl.ListColumns("ID").Index).Formula = _
                "=VLOOKUP('Comps'!" & wsComps.Cells(i, 1).address(False, False) & ",'Comps'!A:G,1,FALSE)"
            
            ' Determine UnitType
            If ws.Cells(i, climate.Column).Value = "Yes" Then
                .Range(1, tbl.ListColumns("Unit Type").Index).Value = "Temp-Controlled"
            Else
                .Range(1, tbl.ListColumns("Unit Type").Index).Value = "Interior"
            End If
            
            ' Calculate SF / Floors
            If ws.Cells(i, stories.Column).Value > 0 Then
                .Range(1, tbl.ListColumns("SF").Index).Value = ws.Cells(i, indoor.Column).Value / ws.Cells(i, stories.Column).Value
            Else
                .Range(1, tbl.ListColumns("SF").Index).Value = ws.Cells(i, indoor.Column).Value
            End If
            
            .Range(1, tbl.ListColumns("Floors").Index).Value = ws.Cells(i, stories.Column).Value
            
'            ' Copy previous column 5 if blank
'            If .Range(1, tbl.ListColumns("SomeOtherColumn").Index).Value = "" Then
'                .Range(1, tbl.ListColumns("SomeOtherColumn").Index).Value = _
'                    tbl.DataBodyRange(tbl.ListRows.count - 1, tbl.ListColumns("SomeOtherColumn").Index).Value
'            End If
        End With

    Next i
'ErrHandler:
'    MsgBox Err.Description, vbCritical, "Missing Climate/RSF Drive-up/RSF Indoor Column"
End Sub
