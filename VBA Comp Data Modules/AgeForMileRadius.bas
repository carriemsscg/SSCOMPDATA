Attribute VB_Name = "AgeForMileRadius"
Sub PullAgePercentsForMileRadii()
    
    Dim wb As Workbook
    Dim wsTable As Worksheet
    Dim fd As FileDialog
    Dim filePath As String
    Dim count As Variant
    Dim total As Double
    Dim dataWB As Workbook
    Dim wsData As Worksheet
    
    'pull age data
    ' Specify the path to the file
    filePath = GetPath(title:="Select Detailed Age Summary File", initialPath:=Application.ThisWorkbook.Path)
    If filePath = "" Then Exit Sub
    Set dataWB = Workbooks.Open(filePath)

    Set wsData = dataWB.Sheets(1)
    
    Set wb = ThisWorkbook
    
    Set wsTables = wb.Sheets("Study Tables")
    
    ageRanges = Array(66, 68, 70, 72, 78)
    'get total pop for 2024
    total = wsTables.Range("O13").Value
    
    count = PullAgeData(wsTables, wsData, ageRanges, total, "T", 65)
    
'    Call dudechartgen(count)
    
    Call ConvertAgeandWriteToTableRow(wsTables, count, total, "W", 27)
    
    
    'Close the data workbook
    dataWB.Close SaveChanges:=False
End Sub
