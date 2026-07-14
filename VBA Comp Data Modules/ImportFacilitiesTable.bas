Attribute VB_Name = "ImportFacilitiesTable"
Option Explicit
' ENTRY POINT
Public Sub Import_Facilities()
    Dim fso As Object
    Dim filePath As String
    Dim extension As String
    Dim resp As VbMsgBoxResult
Do
    filePath = GetPath(title:="Select File with Competitors", initialPath:=Application.ThisWorkbook.Path)
    If filePath = "" Then Exit Sub

    Set fso = CreateObject("Scripting.FileSystemObject")
    extension = LCase$(fso.GetExtensionName(filePath))
    
    Select Case extension
        Case "xlsx"
            tractFacilities filePath
            Exit Do

        Case "kml"
            googleEarthFacilities filePath
            Exit Do

        Case Else
            resp = MsgBox("Wrong file type selected. Select KML or xlsx File.", vbRetryCancel + vbCritical, "File Error")
            If resp = vbCancel Then Exit Sub
    End Select
Loop

    Application.DisplayAlerts = False
    cleanFacilityTable ThisWorkbook.Sheets("Comps").ListObjects("compsTbl")
    SortFacilities_Table ThisWorkbook.Sheets("Comps").ListObjects("compsTbl")
    IDfacility_Table ThisWorkbook.Sheets("Comps").ListObjects("compsTbl")
    Application.DisplayAlerts = True

End Sub
' TRACTIQ XLSX IMPORT
Public Sub tractFacilities(ByVal filePath As String)
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim compsWS As Worksheet
    Dim compsTbl As ListObject
    Dim wsMeasure As Worksheet
    Dim measureTbl As ListObject

    Dim headers As Object
    Dim climate As Range, driveUp As Range, indoor As Range, stories As Range

    Dim lastrow As Long, lastCol As Long
    Dim c As Long, i As Long
    Dim key As Variant
    Dim newCompsRow As ListRow
    Dim newMeasureRow As ListRow

    Set wb = Workbooks.Open(filePath)
    Set compsWS = ThisWorkbook.Sheets("Comps")
    Set compsTbl = compsWS.ListObjects("compsTbl")
    Set wsMeasure = ThisWorkbook.Sheets("Measure")
    Set measureTbl = wsMeasure.ListObjects("tblMeasure") ' Ensure required columns exist IN THE TABLE(not just the worksheet)
    
    EnsureTableColumnExists compsTbl, "Management Type", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Operating Status", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Facility ID", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Website", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Project Description", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Last Updated Date", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Project Status", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Project Notes", compsTbl.ListColumns.count + 1

    c = 4
    For Each ws In wb.Worksheets
        If ws.name Like "*Radius*" Then

            ThisWorkbook.Sheets("Study Tables").Cells(2, c).Value = Split(ws.name, " ")(1) & "-Mile"

            If c = 6 Then

                lastCol = ws.Cells(1, ws.Columns.count).End(xlToLeft).Column
                lastrow = ws.Cells(ws.Rows.count, 1).End(xlUp).row

                Set climate = ws.Rows(1).find("Has Climate Control", LookAt:=xlWhole)
                Set driveUp = ws.Rows(1).find("Rentable Drive-up Square Footage", LookAt:=xlWhole)
                Set indoor = ws.Rows(1).find("Rentable Indoor Square Footage", LookAt:=xlWhole)
                Set stories = ws.Rows(1).find("Stories", LookAt:=xlWhole) ' Basic guards so we don't crash if header text changes
                If climate Is Nothing Or driveUp Is Nothing Or indoor Is Nothing Or stories Is Nothing Then
                    MsgBox "One or more required columns were not found on sheet: " & ws.name, vbCritical
                    wb.Close SaveChanges:=False
                    Exit Sub
                End If

                Set headers = GetHeaderMap_Table(compsTbl, ws)
                For i = 2 To lastrow

                    '---Add a row to compsTbl and fill mapped columns---
                    Set newCompsRow = compsTbl.ListRows.Add
                    For Each key In headers.Keys
                        newCompsRow.Range(1, headers(key)(0)).Value = ws.Cells(i, headers(key)(1)).Value
                    Next key

                    '---Add Drive-Up row to Measure table---
                    Set newMeasureRow = measureTbl.ListRows.Add
                    With newMeasureRow
                        .Range(1, measureTbl.ListColumns("Facility ID").Index).Value = ws.Cells(i, "A").Value
                        .Range(1, measureTbl.ListColumns("Unit Type").Index).Value = "Drive-Up"
                        .Range(1, measureTbl.ListColumns("SF").Index).Value = ws.Cells(i, driveUp.Column).Value
                        .Range(1, measureTbl.ListColumns("Floors").Index).Value = 1
                    End With

                    '---Add Interior/Temp-Controlled row to Measure table---
                    Set newMeasureRow = measureTbl.ListRows.Add
                    With newMeasureRow
                        .Range(1, measureTbl.ListColumns("Facility ID").Index).Value = ws.Cells(i, "A").Value

                        If ws.Cells(i, climate.Column).Value = "Yes" Then
                            .Range(1, measureTbl.ListColumns("Unit Type").Index).Value = "Temp-Controlled"
                        Else
                            .Range(1, measureTbl.ListColumns("Unit Type").Index).Value = "Interior"
                        End If

                        .Range(1, measureTbl.ListColumns("SF").Index).Value = ws.Cells(i, indoor.Column).Value
                        .Range(1, measureTbl.ListColumns("Floors").Index).Value = ws.Cells(i, stories.Column).Value
                    End With

                Next i
            End If

            c = c + 1
        End If
    Next ws

    wb.Close SaveChanges:=False
    MsgBox "TractIQ data successfully copied.", vbInformation

End Sub
' GOOGLE EARTH(KML)IMPORT
Public Sub googleEarthFacilities(ByVal filePath As String)
    Dim xmlDoc As Object
    Dim nodeList As Object
    Dim node As Object
    Dim coordNode As Object

    Dim compsWS As Worksheet
    Dim compsTbl As ListObject
    Dim wsTables As Worksheet

    Dim placemarkCount As Long
    Dim coordLoc As String
    Dim c As Long

    Dim siteLat As Double, siteLng As Double
    Dim lat As Double, lng As Double
    Dim dist As Double

    Dim placemarkName As String
    Dim addr As String
    Dim phone As String

    ' Load XML
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    If Not xmlDoc.Load(filePath) Then
        MsgBox "Failed to load KML file.", vbCritical
        Exit Sub
    End If

    xmlDoc.SetProperty "SelectionNamespaces", "xmlns:kml='http://www.opengis.net/kml/2.2'"
    Set nodeList = xmlDoc.SelectNodes("//kml:Placemark")
    Set compsWS = ThisWorkbook.Sheets("Comps")
    Set compsTbl = compsWS.ListObjects("compsTbl")
    Set wsTables = ThisWorkbook.Sheets("Study Tables") ' Ensure columns exist in the table(only the ones we touch here)
    EnsureTableColumnExists compsTbl, "Facility Name", 1
    EnsureTableColumnExists compsTbl, "Address", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Phone", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Latitude", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Longitude", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Distance", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Operating Status", compsTbl.ListColumns.count + 1
    EnsureTableColumnExists compsTbl, "Facility ID", compsTbl.ListColumns.count + 1

    placemarkCount = 0
    c = 4

    For Each node In nodeList
        placemarkCount = placemarkCount + 1

        ' Pick the right coordinate path
        If Not node.SelectSingleNode("kml:MultiGeometry") Is Nothing Then
            coordLoc = "kml:MultiGeometry/kml:Point/kml:coordinates"
        Else
            coordLoc = "kml:Point/kml:coordinates"
        End If

        Set coordNode = node.SelectSingleNode(coordLoc)
        If coordNode Is Nothing Then
            Debug.Print "Skipping placemark with no coordinates"
            GoTo ContinueNode
        End If

        ' First placemark=site point
        If placemarkCount = 1 Then
            ' KML coordinate order is LONGITUDE,LATITUDE[,ALT]
            SplitCoordKML coordNode.Text, siteLat, siteLng

        ' Next few placemarks sometimes store radius rings/names
        ElseIf placemarkCount >= 2 And placemarkCount <= 4 Then
            If Not node.SelectSingleNode("kml:name") Is Nothing Then
                wsTables.Cells(2, c).Value = node.SelectSingleNode("kml:name").Text
                c = c + 1
            End If

        Else
            ' Competitor placemark
            SplitCoordKML coordNode.Text, lat, lng
            
            dist = haversinemiles(siteLat, siteLng, lat, lng)
            addr = GetNodeText(node, "kml:address", "N/A")
            placemarkName = GetNodeText(node, "kml:name", "N/A")
            
            phone = GetNodeText(node, "kml:phoneNumber", "N/A") ' Append to compsTbl
            
            Dim lr As ListRow
            Set lr = compsTbl.ListRows.Add
            lr.Range(1, compsTbl.ListColumns("Site Lat").Index).Value = siteLat
            lr.Range(1, compsTbl.ListColumns("Site Long").Index).Value = siteLng
            lr.Range(1, compsTbl.ListColumns("Facility Name").Index).Value = placemarkName
            lr.Range(1, compsTbl.ListColumns("Address").Index).Value = addr
            lr.Range(1, compsTbl.ListColumns("Phone").Index).Value = phone
            lr.Range(1, compsTbl.ListColumns("Latitude").Index).Value = lat
            lr.Range(1, compsTbl.ListColumns("Longitude").Index).Value = lng
            lr.Range(1, compsTbl.ListColumns("Distance").Index).Value = dist
            lr.Range(1, compsTbl.ListColumns("Operating Status").Index).Value = "Operating Facility"

        End If

ContinueNode:
    Next node

    AssignFacilityID_Table compsTbl, "Facility ID", "Facility Name"
    MsgBox "Google Earth facilities imported successfully.", vbInformation

End Sub
' HELPERS
' KML coords are "lon,lat,alt"
Public Sub SplitCoordKML(ByVal coords As String, ByRef lat As Double, ByRef lng As Double)
    Dim parts() As String
    parts = Split(coords, ",") ' parts(0)=longitude,parts(1)=latitude
    lng = CDbl(Trim$(parts(0)))
    lat = CDbl(Trim$(parts(1)))
End Sub
Private Function GetNodeText(ByVal node As Object, ByVal xPath As String, ByVal defaultValue As String) As String
    On Error GoTo SafeExit
    If Not node.SelectSingleNode(xPath) Is Nothing Then
        GetNodeText = node.SelectSingleNode(xPath).Text
    Else
        GetNodeText = defaultValue
    End If
    Exit Function
SafeExit:
    GetNodeText = defaultValue
End Function
Private Function Deg2Rad(ByVal deg As Double) As Double
    Deg2Rad = deg * 3.14159265358979 / 180#
End Function
' Correct miles using Haversine
Private Function haversinemiles(ByVal lat1 As Double, ByVal lon1 As Double, ByVal lat2 As Double, ByVal lon2 As Double) As Double

    Const r As Double = 3958.8 ' Earth radius miles
    Dim phi1 As Double, phi2 As Double
    Dim dPhi As Double, dLam As Double
    Dim a As Double, c As Double

    phi1 = Deg2Rad(lat1)
    phi2 = Deg2Rad(lat2)
    dPhi = Deg2Rad(lat2 - lat1)
    dLam = Deg2Rad(lon2 - lon1)
    a = Sin(dPhi / 2#) ^ 2# + Cos(phi1) * Cos(phi2) * Sin(dLam / 2#) ^ 2#

    ' Clamp a to [0,1] to avoid floating point domain issues
    If a < 0# Then a = 0#
    If a > 1# Then a = 1#

    c = 2# * WorksheetFunction.Atan2(Sqr(1# - a), Sqr(a))
    haversinemiles = r * c

End Function

' Ensure a column exists inside a ListObject(table). Returns its index.
Public Function EnsureTableColumnExists(ByVal lo As ListObject, ByVal headerName As String, ByVal position As Long) As Long
    Dim lc As ListColumn

    On Error Resume Next
    Set lc = lo.ListColumns(headerName)
    On Error GoTo 0

    If lc Is Nothing Then
        ' position bounds
        If position < 1 Then position = 1
        If position > lo.ListColumns.count + 1 Then position = lo.ListColumns.count + 1

        Set lc = lo.ListColumns.Add(position)
        lc.name = headerName
    End If

    EnsureTableColumnExists = lc.Index
End Function
' Build a map: destHeader-> Array(destTableColIndex,sourceSheetColIndex)
Public Function GetHeaderMap_Table(ByVal destTbl As ListObject, ByVal sourceWS As Worksheet) As Object

    Dim map As Object
    Dim lc As ListColumn
    Dim srcHeader As String
    Dim destHeader As String
    Dim sourceCol As Range

    Set map = CreateObject("Scripting.Dictionary")
    For Each lc In destTbl.ListColumns
        destHeader = lc.name

        Select Case destHeader
            Case "Facility Name": srcHeader = "Company"
            Case "Address":       srcHeader = "Full Address"
            Case "Lat":           srcHeader = "Latitude"
            Case "Long":          srcHeader = "Longitude"
            Case "Distance":      srcHeader = "Distance (miles)"
            Case Else:            srcHeader = destHeader
        End Select

        Set sourceCol = sourceWS.Rows(1).find(What:=Trim$(srcHeader), LookAt:=xlWhole)
        If Not sourceCol Is Nothing Then
            map(destHeader) = Array(lc.Index, sourceCol.Column)
        Else
            ' Not fatal—some columns are optional
            Debug.Print "Can't find source column for: " & srcHeader
        End If
    Next lc

    Set GetHeaderMap_Table = map
End Function
' Assign Facility IDs for rows that have a name but no Facility ID
Public Sub AssignFacilityID_Table(ByVal lo As ListObject, ByVal facilityIDHeader As String, ByVal nameHeader As String)
    Dim idCol As Long, nameCol As Long
    Dim r As Long
    Dim nextSeq As Long
    Dim stamp As String

    idCol = EnsureTableColumnExists(lo, facilityIDHeader, lo.ListColumns.count + 1)
    nameCol = EnsureTableColumnExists(lo, nameHeader, 1)
    
    If lo.DataBodyRange Is Nothing Then Exit Sub

    stamp = Format$(Now, "yymm")
    nextSeq = 1

    For r = 1 To lo.ListRows.count
        If Len(Trim$(lo.DataBodyRange(r, nameCol).Value)) > 0 Then
            If Len(Trim$(lo.DataBodyRange(r, idCol).Value)) = 0 Then
                lo.DataBodyRange(r, idCol).Value = stamp & Format$(nextSeq, "000")
                nextSeq = nextSeq + 1
            End If
        End If
    Next r

End Sub
' Sort the table by Operating Status then Distance
Public Sub SortFacilities_Table(ByVal lo As ListObject)
    Dim statusCol As ListColumn, distCol As ListColumn

    On Error Resume Next
    Set statusCol = lo.ListColumns("Operating Status")
    Set distCol = lo.ListColumns("Distance")
    On Error GoTo 0

    If statusCol Is Nothing Or distCol Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub

    With lo.Sort
        .SortFields.Clear

        .SortFields.Add key:=statusCol.Range, SortOn:=xlSortOnValues, _
            Order:=xlAscending, CustomOrder:="Operating Facility,Development Site"

        .SortFields.Add key:=distCol.Range, _
            SortOn:=xlSortOnValues, Order:=xlAscending, _
            DataOption:=xlSortNormal

        .Header = xlYes
        .Apply
    End With

End Sub
' Assign sequential IDs in column "ID" for Operating Facilities
Public Sub IDfacility_Table(ByVal lo As ListObject)
    Dim idCol As Long, statusCol As Long
    Dim r As Long
    Dim nextID As Long

    idCol = EnsureTableColumnExists(lo, "ID", 1)
    statusCol = EnsureTableColumnExists(lo, "Operating Status", lo.ListColumns.count + 1)
    
    If lo.DataBodyRange Is Nothing Then Exit Sub

    nextID = 1
    For r = 1 To lo.ListRows.count
        If lo.DataBodyRange(r, statusCol).Value = "Operating Facility" Then
            lo.DataBodyRange(r, idCol).Value = nextID
            nextID = nextID + 1
        End If
    Next r

End Sub
Public Sub cleanFacilityTable(ByVal tbl As ListObject)
    Dim r As Long
    Dim addCol As Long, cellVal As String
    
    addCol = tbl.ListColumns("Address").Index
    
    For r = 1 To tbl.ListRows.count
    
        cellVal = Trim(tbl.DataBodyRange(r, addCol).Value)
        
        If Right(cellVal, 5) = ", USA" Then
            tbl.DataBodyRange(r, addCol).Value = Left(cellVal, Len(cellVal) - 5)
        End If
    Next r
    
    'remove duplicates based on address column
    tbl.Range.RemoveDuplicates Columns:=Array(tbl.ListColumns("Address").Index), Header:=xlYes
End Sub
