Attribute VB_Name = "PullCitySummaryData"
Sub PullCitySummaryData()
    Dim wsTable As Worksheet, wsData As Worksheet
    Dim filePath As String
    Dim count As Variant
    Dim total As Double
    Dim ageRanges As Variant
    Dim rowOffset As Long
    Dim test As Variant
    Dim dataWB As Workbook
    
    Set wsTables = ThisWorkbook.Sheets("Study Tables")
    
    MsgBox "Select City Executive Summary Sheet:"
    filePath = GetPath(title:="Select the City's Summary Data", initialPath:=Application.ThisWorkbook.Path)
    If filePath = "" Then Exit Sub
    Set dataWB = Workbooks.Open(filePath)

    Set headerCell = dataWB.Sheets(1).Range("A1:C30").find(Trim("Population"), LookIn:=xlValues, lookat:=xlWhole, searchOrder:=xlByRows)

    'if the header is found
    If Not headerCell Is Nothing Then
        'Get the col number of the header cell
        rowOffset = headerCell.row
    Else
        MsgBox "Error: Header Not Found!"
        Exit Sub
    End If
    With dataWB.Sheets(1)
        'pull city population data
         wsTables.Cells(15, "X").Value = .Cells(3 + rowOffset, "B").Value '2024 pop estimate
         wsTables.Cells(16, "X").Value = .Cells(4 + rowOffset, "B").Value '2029 pop projection
         wsTables.Cells(17, "X").Value = .Cells(7 + rowOffset, "B").Value 'growth 2024-2029

         'Median age
         Set age = .Range("A10:A35").find("Age")
         wsTables.Cells(20, "Z").Value = .Cells(1 + age.row, "B").Value

         'Household Income
         Set householdInc = .Range("A35:A55").find("Median Household Income")
         wsTables.Cells(20, "X").Value = .Cells(1 + householdInc.row, "B").Value 'Median
         wsTables.Cells(21, "X").Value = .Cells(6 + householdInc.row, "B").Value    'Average

    End With

    'Close the data workbook
    dataWB.Close SaveChanges:=False
'    pull age data
'    Specify the path to the file
    MsgBox "Select the City's Detailed Age Profile:"
    filePath = GetPath(title:="Select Detailed Age Summary File", initialPath:=Application.ThisWorkbook.Path)
    If filePath = "" Then Exit Sub
    
    Set dataWB = Workbooks.Open(filePath)
    
    Set headerCell = dataWB.Sheets(1).Range("A1:A40").find(Trim("Total Population by Detailed Age"), LookIn:=xlValues, lookat:=xlWhole, searchOrder:=xlByRows)
    'if the header is found
    If Not headerCell Is Nothing Then
        'Get the col number of the header cell
        rowOffset = headerCell.row
    Else
        MsgBox "Error: Header Not Found!"
        Exit Sub
    End If

    'set the parameters for the age ranges
    ageRanges = Array(rowOffset + 16, rowOffset + 22, rowOffset + 26, rowOffset + 30, rowOffset + 35)
    
    'get total pop for market
    total = wsTables.Range("X15").Value
    
    'pull age data
    count = PullAgeData(wsTables, dataWB.Sheets(1), ageRanges, total, "D", rowOffset + 2)

    'write results to table
    Call ConvertAgeandWriteToTableCol(wsTables, count, total, 15, "Z")
    
    'Close the data workbook
    dataWB.Close SaveChanges:=False

End Sub


