Attribute VB_Name = "ImportCompetitorsDONTUSE"
Option Explicit

' =========================
' Master Sub
' =========================
Sub Import_Facilities()

    Dim fso As Object
    Dim filePath As String
    Dim extension As String
    Dim resp As VbMsgBoxResult
    Dim wsComps As Worksheet

    filePath = GetPath(title:="Select File with Competitors", _
                       initialPath:=Application.ThisWorkbook.Path)
    If filePath = "" Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    extension = LCase(fso.GetExtensionName(filePath))

    If extension = "xlsx" Then
        tractFacilities filePath

    ElseIf extension = "kml" Then
        googleEarthFacilities filePath

    Else
        resp = MsgBox("Wrong file type selected. Select KML or xlsx File.", _
                      vbRetryCancel + vbCritical, "File Error")
        If resp = vbRetry Then
            filePath = GetPath(title:="Select File with Competitors", _
                               initialPath:=Application.ThisWorkbook.Path)
            If filePath = "" Then Exit Sub
        Else
            Exit Sub
        End If
    End If

    Set wsComps = ThisWorkbook.Sheets("Comps")

    Application.DisplayAlerts = False
    SortFacilities wsComps
    IDfacility wsComps, True
    Application.DisplayAlerts = True

End Sub
Sub tractFacilities(ByVal filePath As String)

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsComps As Worksheet
    Dim wsMeasure As Worksheet
    Dim tbl As ListObject

    Dim headers As Object
    Dim climate As Range, driveUp As Range, indoor As Range, stories As Range

    Dim compsLastRow As Long
    Dim lastrow As Long, lastCol As Long
    Dim c As Long
    Dim i As Long
    Dim key As Variant
    Dim newRow As ListRow

    Set wb = Workbooks.Open(filePath)
    Set wsComps = ThisWorkbook.Sheets("Comps")
    Set wsMeasure = ThisWorkbook.Sheets("Measure")
    Set tbl = wsMeasure.ListObjects("tblMeasure")

    compsLastRow = wsComps.Cells(wsComps.Rows.count, 1).End(xlUp).row

    EnsureColumnExists wsComps, "Management Type", 10
    EnsureColumnExists wsComps, "Operating Status", 11
    EnsureColumnExists wsComps, "Facility ID", 12
    EnsureColumnExists wsComps, "Website", 13
    EnsureColumnExists wsComps, "Project Description", 14
    EnsureColumnExists wsComps, "Last Updated", 15
    EnsureColumnExists wsComps, "Project Status", 16
    EnsureColumnExists wsComps, "Project Notes", 17

    c = 4
    For Each ws In wb.Worksheets

        If ws.name Like "*Radius*" Then
            ThisWorkbook.Sheets("Study Tables").Cells(2, c).Value = _
                Split(ws.name, " ")(1) & "-Mile"

            If c = 6 Then

                lastCol = ws.Cells(1, ws.Columns.count).End(xlToLeft).Column
                lastrow = ws.Cells(ws.Rows.count, 1).End(xlUp).row

                Set climate = ws.Rows(1).find("Has Climate Control", LookAt:=xlWhole)
                Set driveUp = ws.Rows(1).find("Rentable Drive-up Square Footage", LookAt:=xlWhole)
                Set indoor = ws.Rows(1).find("Rentable Indoor Square Footage", LookAt:=xlWhole)
                Set stories = ws.Rows(1).find("Stories", LookAt:=xlWhole)

                Set headers = GetHeaderMap(wsComps, ws)

                For i = 2 To lastrow

                    ' ----- COMPS -----
                    For Each key In headers.Keys
                        wsComps.Cells(compsLastRow + (i - 1), headers(key)(0)).Value = _
                            ws.Cells(i, headers(key)(1)).Value
                    Next key

                    ' ----- DRIVE-UP -----
                    Set newRow = tbl.ListRows.Add
                    With newRow
                        .Range(1, tbl.ListColumns("Facility ID").Index).Value = ws.Cells(i, "A").Value
                        .Range(1, tbl.ListColumns("Unit Type").Index).Value = "Drive-Up"
                        .Range(1, tbl.ListColumns("SF").Index).Value = ws.Cells(i, driveUp.Column).Value
                        .Range(1, tbl.ListColumns("Floors").Index).Value = 1
                    End With

                    ' ----- INTERIOR / TEMP -----
                    Set newRow = tbl.ListRows.Add
                    With newRow
                        .Range(1, tbl.ListColumns("Facility ID").Index).Value = ws.Cells(i, "A").Value

                        If ws.Cells(i, climate.Column).Value = "Yes" Then
                            .Range(1, tbl.ListColumns("Unit Type").Index).Value = "Temp-Controlled"
                        Else
                            .Range(1, tbl.ListColumns("Unit Type").Index).Value = "Interior"
                        End If

                        .Range(1, tbl.ListColumns("SF").Index).Value = ws.Cells(i, indoor.Column).Value
                        .Range(1, tbl.ListColumns("Floors").Index).Value = ws.Cells(i, stories.Column).Value
                    End With

                Next i
            End If

            c = c + 1
        End If
    Next ws

    wb.Close SaveChanges:=False
    MsgBox "TractIQ data successfully copied.", vbInformation

End Sub
Sub googleEarthFacilities(ByVal filePath As String)

    Dim xmlDoc As Object
    Dim nodeList As Object
    Dim node As Object
    Dim coordNode As Object

    Dim ws As Worksheet
    Dim wsTables As Worksheet

    Dim facilityID As Range, Status As Range
    Dim facilityIDcol As Long, statusCol As Long

    Dim i As Long, latRow As Long
    Dim placemarkCount As Long
    Dim coordLoc As String

    Dim siteLat As Double, siteLng As Double
    Dim lat As Double, lng As Double
    Dim lat1 As Double, lat2 As Double, deltaLng As Double, deltalat As Double
    Dim dist As Double

    ' Load XML
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    If Not xmlDoc.Load(filePath) Then
        MsgBox "Failed to load KML file.", vbCritical
        Exit Sub
    End If

    xmlDoc.SetProperty "SelectionNamespaces", "xmlns:kml='http://www.opengis.net/kml/2.2'"
    Set nodeList = xmlDoc.SelectNodes("//kml:Placemark")

    Set ws = ThisWorkbook.Sheets("Comps")
    Set wsTables = ThisWorkbook.Sheets("Study Tables")

    latRow = ws.Cells(ws.Rows.count, 2).End(xlUp).row + 1
    i = latRow

    Set facilityID = ws.Rows(1).find("Facility ID", LookAt:=xlWhole)
    Set Status = ws.Rows(1).find("Operating Status", LookAt:=xlWhole)

    If facilityID Is Nothing Or Status Is Nothing Then
        MsgBox "Required headers not found.", vbCritical
        Exit Sub
    End If

    facilityIDcol = facilityID.Column
    statusCol = Status.Column

    placemarkCount = 0

For Each node In nodeList
    placemarkCount = placemarkCount + 1

    If Not node.SelectSingleNode("kml:MultiGeometry") Is Nothing Then
        coordLoc = "kml:MultiGeometry/kml:Point/kml:coordinates"
    Else
        coordLoc = "kml:Point/kml:coordinates"
    End If

    Set coordNode = node.SelectSingleNode(coordLoc)

    If Not coordNode Is Nothing Then

        If placemarkCount = 1 Then
            Call SplitCoord(coordNode.Text, siteLat, siteLng)
        Else
            Call SplitCoord(coordNode.Text, lat, lng)

            Dim colLat As Long, colLon As Long, colSiteLat As Long, colSiteLon As Long, colDist As Long
            Dim lastrow As Long
            
            colLat = ws.Rows(1).find("Latitude", xlWhole).Column
            colLon = ws.Rows(1).find("Longitude", xlWhole).Column
            colSiteLat = ws.Rows(1).find("Site Lat", xlWhole).Column
            colSiteLon = ws.Rows(1).find("Site Lon", xlWhole).Column
            colDist = ws.Rows(1).find("Distance", xlWhole).Column
            
            lastrow = ws.Cells(ws.Rows.count, colLat).End(xlUp).row
            
            =IFERROR(IF([@Longitude]=0,"",3959*ACOS(SIN(RADIANS([@Latitude]))*SIN(RADIANS([Site Lat]))+COS(RADIANS([@Latitude]))*COS(RADIANS([Site Lat]))*COS(RADIANS([@Longitude])-RADIANS([Site Lon])))),"")

            ws.Cells(i, "E").Value = dist
            ws.Cells(i, statusCol).Value = "Operating Facility"
            i = i + 1
        End If

    Else
        Debug.Print "Skipping placemark with no coordinates"
    End If

Next node

    AssignFacilityID ws, facilityIDcol

    MsgBox "Google Earth facilities imported successfully.", vbInformation

End Sub
Sub SplitCoord(ByVal coords As String, ByRef lat As Double, ByRef lng As Double)
    Dim parts() As String

    parts = Split(coords, ",")

    lat = CDbl(Trim(parts(0)))
    lng = CDbl(Trim(parts(1)))
End Sub
Sub AssignFacilityID(ByVal ws As Worksheet, ByVal facilityIDcol As Long)
    Dim lastrow As Long
    Dim nextKmlSeq As Long
    Dim stamp As String
    Dim nameCol As String, r As Long
    
    nameCol = "B"
    
    lastrow = ws.Cells(ws.Rows.count, nameCol).End(xlUp).row
    If lastrow < 2 Then Exit Sub

    stamp = Format(Now, "yymmdd")
    nextKmlSeq = 1

    For r = 2 To lastrow
        'If Facility ID blank but the row looks like a KML-added comp (has a name), generate one
        If Len(Trim$(ws.Cells(r, nameCol).Value)) > 0 Then
            If Len(Trim$(ws.Cells(r, facilityIDcol).Value)) = 0 Then
                ws.Cells(r, facilityIDcol).Value = stamp & Format(nextKmlSeq, "0000")
                nextKmlSeq = nextKmlSeq + 1
            End If
        End If
    Next r
End Sub
Function GetHeaderMap(destWS As Worksheet, sourceWS As Worksheet) As Object

    Dim map As Object
    Dim lastCol As Long
    Dim c As Long
    Dim srcHeader As String
    Dim destHeader As String
    Dim sourceCol As Range

    Set map = CreateObject("Scripting.Dictionary")

    lastCol = destWS.Cells(1, destWS.Columns.count).End(xlToLeft).Column

    For c = 1 To lastCol

        destHeader = destWS.Cells(1, c).Value

        Select Case destHeader
            Case "Facility Name": srcHeader = "Company"
            Case "Address":       srcHeader = "Full Address"
            Case "Lat":           srcHeader = "Latitude"
            Case "Long":          srcHeader = "Longitude"
            Case "Distance":      srcHeader = "Distance (miles)"
            Case Else:            srcHeader = destHeader
        End Select

        Set sourceCol = sourceWS.Rows(1).find(What:=Trim(srcHeader), LookAt:=xlWhole)

        If Not sourceCol Is Nothing Then
            map(destHeader) = Array(c, sourceCol.Column)
        Else
            Debug.Print "Can't find column: " & srcHeader
        End If

    Next c

    Set GetHeaderMap = map

End Function
Function EnsureColumnExists(ws As Worksheet, _
                            headerName As String, _
                            insertAfterCol As Long) As Long

    Dim headerCell As Range
    Dim newCol As Long

    Set headerCell = ws.Rows(1).find(What:=headerName, LookAt:=xlWhole)

    If headerCell Is Nothing Then
        newCol = insertAfterCol + 1
        ws.Columns(newCol).Insert Shift:=xlToRight
        ws.Cells(1, newCol).Value = headerName

        ws.Columns(insertAfterCol).Copy
        ws.Columns(newCol).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False

        EnsureColumnExists = newCol
    Else
        EnsureColumnExists = headerCell.Column
    End If

End Function
Sub IDfacility(ByVal ws As Worksheet, Header As Boolean)

    Dim lastrow As Long
    Dim i As Long
    Dim r As Long
    Dim p As Long

    lastrow = ws.Cells(ws.Rows.count, "B").End(xlUp).row

    r = 1
    i = 1

    If Header = True Then r = r + 1

    For p = r To lastrow
        If ws.Cells(p, "L").Value = "Operating Facility" Then
            ws.Cells(p, 1).Value = i
            i = i + 1
        End If
    Next p

End Sub
Sub SortFacilities(ByVal ws As Worksheet)

    Dim lastrow As Long
    Dim statusCol As Long
    Dim Status As Range

    lastrow = ws.Cells(ws.Rows.count, "B").End(xlUp).row

    Set Status = ws.Rows(1).find(What:="Operating Status", LookAt:=xlWhole)
    If Status Is Nothing Then Exit Sub   ' safety guard

    statusCol = Status.Column

    With ws.Sort
        .SortFields.Clear

        ' Push development sites to the bottom
        .SortFields.Add _
            key:=ws.Range(ws.Cells(2, statusCol), ws.Cells(lastrow, statusCol)), _
            SortOn:=xlSortOnValues, _
            Order:=xlAscending, _
            CustomOrder:="Operating Facility,Development Site"

        ' Sort by distance
        .SortFields.Add _
            key:=ws.Range("E2:E" & lastrow), _
            SortOn:=xlSortOnValues, _
            Order:=xlAscending, _
            DataOption:=xlSortNormal

        .SetRange ws.Range("A1:Z" & lastrow)
        .Header = xlYes
        .MatchCase = False
        .Apply
    End With

End Sub
