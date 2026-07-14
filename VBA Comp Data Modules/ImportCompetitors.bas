Attribute VB_Name = "ImportCompetitors"
Option Explicit
' Master Sub
Sub Import_Facilities()
    Dim fso As Object
    Dim filePath As String
    Dim extension As String

    filePath = GetPath(title:="Select File with Competitors", initialPath:=Application.ThisWorkbook.Path)
    If filePath = "" Then Exit Sub
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    'get extention
    extension = fso.getextensionname(filePath)
    
    If extension = ".xlsx" Then
        tractFacilities filePath
    ElseIf extension = ".kml" Then
        googleEarthFacilities filePath

    Else
        resp = MsgBox("Wrong file type selected. Select KML or xlsx File.", vbRetryCancel + vbCritical, "File Error")
        If resp = vbRetry Then
            filePath = GetPath(title:="Select File with Competitors", initialPath:=Application.ThisWorkbook.Path)
            If filePath = "" Then Exit Sub
        Else
            Exit Sub
        End If
    
    Set wsComps = ThisWorkbook.Sheets("Comps")
    'disable messages
    Application.DisplayAlerts = False
    SortFacilities ThisWorkbook.Sheets("Comps")
    IDfacility ThisWorkbook.Sheets("Comps"), True
    Application.DisplayAlerts = True
End Sub
Sub tractFacilities(ByVal filePath As String)
    Dim ws As Worksheet, wb As Workbook
    Dim compsLastRow As Long
    Dim lastRow As Long, C As Long
    Dim headers As Object
    
    Set wb = Workbooks.Open(filePath)
    Set wsComps = ThisWorkbook.Sheets("Comps")
    'clear ID
    compsLastRow = wsComps.Cells(Rows.count, 1).End(xlUp).row
'    If last >= 2 Then
'        wsComps.Range(wsComps.Cells(2, 1), wsComps.Cells(last, 1)).ClearContents
'    End If
    
    'insert extra data columns
    EnsureColumnExists "Management Type", 10
    EnsureColumnExists "Operating Status", 11
    EnsureColumnExists "Facility ID", 12
    EnsureColumnExists "Website", 13
    EnsureColumnExists "Project Description", 14
    EnsureColumnExists "Last Updated", 15
    EnsureColumnExists "Project Status", 16
    EnsureColumnExists "Project Notes", 17
            
    C = 4
    For Each ws In wb.Worksheets
        If ws.Name Like "*Radius*" Then
            ThisWorkbook.Sheets("Study Tables").Cells(2, C).Value = Split(ws.Name, " ")(1) & "-Mile"

            If C = 6 Then
                'pull measurements
                Dim tbl As ListObject, wsMeasure As Worksheet
                Dim climate As Range, driveUp As Range, indoor As Range, storages As Range
                
                lastcol = ws.Cells(1, Columns.count).End(xlToLeft).Column
                lastRow = ws.Cells(Rows.count, 1).End(xlUp).row
                
                Set wsMeasure = ThisWorkbook.Sheets("Measure")
                Set climate = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastcol)).find("Has Climate Control", lookat:=xlWhole)
                Set driveUp = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastcol)).find("Rentable Drive-up Square Footage", lookat:=xlWhole)
                Set indoor = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastcol)).find("Rentable Indoor Square Footage", lookat:=xlWhole)
                Set stories = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastcol)).find("Stories", lookat:=xlWhole)
                Set headers = GetHeaderMap(ThisWorkbook.Sheets("Comps"), ws)
                
                For i = 1 To lastRow
                    
                    For Each Key In headers.keys
                        With wsComps
                            .Cells(compsLastRow + i, headers(Key)(0)).Value = ws.Cells(i + 1, headers(Key)(1)).Value
                            If .Cells(i, "F").Value = "" Then .Cells(i - 1, "F").Copy .Cells(i, "F")
                            If .Cells(i, "G").Value = "" Then .Cells(i - 1, "G").Copy .Cells(i, "G")
                        End With

                    Next Key
                    
                    Set tbl = wsMeasure.ListObjects("tblMeasure")
                            ' ---- Drive-Up row ----
                    Set newRow = tbl.ListRows.Add
                    
                    With newRow
                        ' Formula for ID (VLOOKUP)
'                        .Range(1, tbl.ListColumns("ID").Index).Formula = _
'                            "=VLOOKUP('Comps'!" & ThisWorkbook.ActiveSheet.Cells(i, 1).address(False, False) & ",'Comps'!A:G,1,FALSE)"
                        .Range(1, tbl.ListColumns("Facility ID").Index).Value = ws.Cells(i, "A").Value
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
'                        .Range(1, tbl.ListColumns("ID").Index).Formula = _
'                            "=VLOOKUP('Comps'!" & ThisWorkbook.ActiveSheet.Cells(i, 1).address(False, False) & ",'Comps'!A:G,1,FALSE)"
                        .Range(1, tbl.ListColumns("Facility ID").Index).Value = ws.Cells(i, "A").Value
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
                
            End If
        C = C + 1
        End If
    Next ws

    MsgBox "TractIQ data successfully copied to sheet.", vbInformation
    
    'disable messages
'    Application.DisplayAlerts = False
'    IDfacility ThisWorkbook.Sheets("Comps"), True
'    SortFacilities ThisWorkbook.Sheets("Comps")
    wb.Close
'    Application.DisplayAlerts = True
End Sub
Sub googleEarthFacilities(ByVal filePath As String)
    Dim xmlDoc As Object
    Dim nodeList As Object
    Dim node As Object
    Dim filePath As String
    Dim placemarkName As String, coordinates As String, address As String, phone As String
    Dim fd As FileDialog
    Dim ws As Worksheet
    Dim i As Integer
    Dim placemarkCount As Integer
    Dim wsTables As Worksheet
    Dim C As Integer
    Dim coordLoc As String
    Dim lastRow As Integer
    
    
    ' Create an instance of the XMLDocument
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    
    ' Load the KML/XML file
    If Not xmlDoc.Load(filePath) Then
        MsgBox "Failed to load the KML/XML file.", vbExclamation
        Exit Sub
    End If
    
'    xmlDoc.Encoding = "UTF-8"
    
    ' Handle namespaces for default namespace (no prefix)
    xmlDoc.SetProperty "SelectionNamespaces", "xmlns:kml='http://www.opengis.net/kml/2.2'"
    
    ' Get all Placemark nodes using the selectNodes method
    Set nodeList = xmlDoc.SelectNodes("//kml:Placemark")
    
    ' Set worksheet to paste data
    Set ws = ThisWorkbook.Sheets("Comps")
    Set wsTables = ThisWorkbook.Sheets("Study Tables")
    lastRow = wsComps.Cells(Rows.count, 1).End(xlUp).row
    
    'find columns
    Dim facilityIDcol As Long, statusCol As Long
    
    Set facilityID = ws.Rows(1).find(what:="Facility ID", lookat:=xlWhole)
    facilityIDcol = facilityID.Column
    
    Set Status = ws.Rows(1).find(what:="Operating Status", lookat:=xlWhole)
    statusCol = Status.Column
    
    ' Initialize Row Counter
    i = latrow ' start at empty row
    C = 4 'column counter
    placemarkCount = 0 'Counter for the number of placemarks processed
    
    ' Check if any Placemark nodes were found
    If nodeList.Length = 0 Then
        MsgBox "No placemark nodes found."
        Exit Sub
    Else
        MsgBox "Found " & nodeList.Length & " Placemark Nodes.", vbInformation
    End If
    
    Dim siteLat As Double, sitelng As Double
    Dim lat As Double, lng As Double
    ' Loop through Placemark nodes
    For Each node In nodeList
        placemarkCount = placemarkCount + 1
        
        If Not node.SelectSingleNode("kml:MultiGeometry") Is Nothing Then
            coordLoc = "kml:MultiGeometry/kml:Point/kml:coordinates"
        Else
            coordLoc = "kml:Point/kml:coordinates"
        End If
        
'        MsgBox "Current Node: " & node.XML
        
        If placemarkCount = 1 Then
'            ws.Cells(1, "J").Value = node.SelectSingleNode(coordLoc).Text
            Call SplitCoord(node.SelectSingleNode(coordLoc).Text, siteLat, sitelng)
                
        ElseIf placemarkCount >= 2 And placemarkCount <= 4 Then
            'Extract mile radius and place it on the study tables sheet
            wsTables.Cells(2, C).Value = node.SelectSingleNode("kml:name").Text
            C = C + 1
        Else
            'Extract full details for properties
            If Not node.SelectSingleNode("kml:name") Is Nothing Then
                placemarkName = node.SelectSingleNode("kml:name").Text
            Else
                placemarkName = "N/A"
            End If
            
            If Not node.SelectSingleNode("kml:address") Is Nothing Then
                address = node.SelectSingleNode("kml:address").Text
            Else
                address = "N/A"
            End If
            
            If Not node.SelectSingleNode("kml:phoneNumber") Is Nothing Then
                phone = node.SelectSingleNode("kml:phoneNumber").Text
            Else
                phone = "N/A"
            End If
            
            ' Calculate Distance
            Dim dist As Double
            If Not node.SelectSingleNode(coordLoc) Is Nothing Then
                Call SplitCoord(node.SelectSingleNode(coordLoc).Text, lat, lng)
                
                lat1 = WorksheetFunction.Radians(lat)
                lat2 = WorksheetFunction.Radians(siteLat)
                deltaLng = WorksheetFunction.Radians(lng - sitelng)
                
                dist = Sin((lat2 - lat1) / 2) ^ 2 + _
                    Cos(lat1) * Cos(lat2) * Sin(deltaLng / 2) ^ 2
            Else
                coordinates = "N/A"
            End If
            
            ' Output the data into the worksheet
            ws.Cells(i, 2).Value = placemarkName
            ws.Cells(i, 3).Value = address
            ws.Cells(i, 4).Value = phone
            ws.Cells(i, "E").Value = dist
            If ws.Cells(i, "F").Value = "" Then ws.Cells(i - 1, "F").Copy ws.Cells(i, "F")
            If ws.Cells(i, "G").Value = "" Then ws.Cells(i - 1, "G").Copy ws.Cells(i, "G")
            ws.Cells(i, statusCol).Value = "Operating Facility"
            ' Move to next row
            i = i + 1
        End If
        Next node
        
        ' Cleanup
        Set node = Nothing
        Set nodeList = Nothing
        Set xmlDoc = Nothing
        
    AssignFacilityID ws, facilityIDcol
    
    MsgBox "Data successfully copied to sheet.", vbInformation
    
End Sub
Sub SplitCoord(ByVal coords As String, ByRef lat As Double, ByRef lng As Double)
    Dim parts() As String

    parts = Split(coords, ",")

    lat = CDbl(Trim(parts(0)))
    lng = CDbl(Trim(parts(1)))
End Sub
Sub AssignFacilityID(ByVal ws As Worksheet, ByVal facilityIDcol As Long)
    Dim lastRow As Long
    Dim nextKmlSeq As Long
    Dim stamp As String
    Dim nameCol As String
    
    nameCol = "B"
    
    lastRow = ws.Cells(ws.Rows.count, nameCol).End(xlUp).row
    If lastRow < 2 Then Exit Sub

    stamp = Format(Now, "yyyymmdd-hhnn")
    nextKmlSeq = 1

    For r = 2 To lastRow
        'If Facility ID blank but the row looks like a KML-added comp (has a name), generate one
        If Len(Trim$(ws.Cells(r, nameCol).Value)) > 0 Then
            If Len(Trim$(ws.Cells(r, facilityIDcol).Value)) = 0 Then
                ws.Cells(r, facilityIDcol).Value = "KML-" & stamp & "-" & Format(nextKmlSeq, "0000")
                nextKmlSeq = nextKmlSeq + 1
            End If
        End
End Sub
Sub SortFacilities(ByVal ws As Worksheet)

    Dim lastRow As Long, statusCol As Long
    
    lastRow = ws.Cells(ws.Rows.count, "B").End(xlUp).row
    Set Status = ws.Rows(1).find(what:="Operating Status", lookat:=xlWhole)
    statusCol = Status.Column
    
    With ws.Sort
        .SortFields.Clear
        
        'push development sites to the bottom
        .SortFields.Add _
            Key:=ws.Range(ws.Cells(2, statusCol), ws.Cells(lastRow, statusCol)), _
            SortOn:=xlSortOnValues, _
            Order:=xlAscending, _
            CustomOrder:="Operating Facility,Development Site"
            
         'sort on distance
        .SortFields.Add _
            Key:=ws.Range("E2:E" & lastRow), _
            SortOn:=xlSortOnValues, _
            Order:=xlAscending, _
            DataOption:=xlSortNormal

        .SetRange ws.Range("A1:Z" & lastRow)
'        .Header = xlYes
        .MatchCase = False
'        .Orientation = xlTopToBottom
        .Apply
    End With
End Sub
Sub IDfacility(ByVal ws As Worksheet, Header As Boolean)
    Dim i As Integer
    Dim r As Integer

    lastRow = ws.Cells(ws.Rows.count, "B").End(xlUp).row
    r = 1
    i = 1
    
    If Header = True Then
        r = r + 1
    End If
    For p = r To lastRow
        If ws.Cells(p, "L").Value = "Operating Facility" Then
            ws.Cells(p, 1).Value = i
            i = i + 1
        End If
    Next p
End Sub
Function EnsureColumnExists(ws As Worksheet, headerName As String, insertAfterCol As Long) As Long

    Dim ws As Worksheet
    Dim headerCell As Range
    Dim newCol As Long

    Set ws = ThisWorkbook.ActiveSheet

    ' Look for the header in row 1
    Set headerCell = ws.Rows(1).find(what:=headerName, lookat:=xlWhole)

    ' If not found, insert it
    If headerCell Is Nothing Then
        newCol = insertAfterCol + 1
        ws.Columns(newCol).Insert Shift:=xlToRight

        ws.Cells(1, newCol).Value = headerName

        ' Copy formats from the column to the left
        ws.Columns(insertAfterCol).Copy
        ws.Columns(newCol).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False
        
    End If

End Function
Function GetHeaderMap(destWS As Worksheet, sourceWS As Worksheet) As Object
    Dim map As Object
    Dim lastcol As Long
    Dim srcHeader As String, destHeader As String
    Dim sourceCol As Range
    
    Set map = CreateObject("scripting.dictionary")
    
    lastcol = destWS.Cells(1, destWS.Columns.count).End(xlToLeft).Column
    
    For C = 1 To lastcol
        destHeader = destWS.Cells(1, C).Value
        'special name handling
        Select Case destHeader
            Case "Facility Name"
                srcHeader = "Company"
            Case "Address"
                srcHeader = "Full Address"
            Case "Lat"
                srcHeader = "Latitude"
            Case "Long"
                srcHeader = "Longitude"
            Case "Distance"
                srcHeader = "Distance (miles)"
            Case Else
                srcHeader = destHeader
        End Select
        
        Set sourceCol = sourceWS.Rows(1).find(Trim(srcHeader), lookat:=xlWhole)
        If Not sourceCol Is Nothing Then
            map(destHeader) = Array(C, sourceCol.Column)
        Else
            Debug.Print "Cant find: " & srcHeader
        End If
    Next C
    
    Set GetHeaderMap = map 'map that has the name of column mapping to array with (destColnum, sourceColnum)
    
End Function

