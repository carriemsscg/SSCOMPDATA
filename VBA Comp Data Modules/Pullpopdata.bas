Attribute VB_Name = "Pullpopdata"
Sub Pullpopdata()
    Dim wb As Workbook
    Dim wsTable As Worksheet
    Dim fd As FileDialog
    Dim filePath As String
    
    Set wb = ThisWorkbook
    
    Set wsTables = wb.Sheets("Study Tables")
    
    ' Specify the path to the Executive Summary file
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    With fd
        .title = "Select Mile Radii Executive Summary File"
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xlsx"
        .Filters.Add "All Files", "*.*"
        .AllowMultiSelect = False
        .InitialFileName = Application.ActiveWorkbook.Path
        
        If .Show = -1 Then ' If user selects file
            filePath = .SelectedItems(1) ' Get the selected file path
        Else
            MsgBox "No file selected.", vbExclamation
            Exit Sub
        End If
    End With
    
    Set dataWB = Workbooks.Open(filePath)
    
    With dataWB.Sheets(1)
        'pull population data
        Set pop = .Range("A8:A20").find(Trim("Population"), LookIn:=xlValues, lookat:=xlWhole, searchOrder:=xlByRows)
        
         wsTables.Cells(13, "M").Value = .Cells(pop.row + 3, "B").Value
         wsTables.Cells(13, "N").Value = .Cells(pop.row + 3, "C").Value
         wsTables.Cells(13, "O").Value = .Cells(pop.row + 3, "D").Value
         
         'pull population data
         wsTables.Cells(13, "S").Value = .Cells(pop.row + 4, "B").Value
         wsTables.Cells(13, "T").Value = .Cells(pop.row + 4, "C").Value
         wsTables.Cells(13, "U").Value = .Cells(pop.row + 4, "D").Value
         
        'fill household data
        Set house = .Range("A55:A70").find("Housing Unit Summary", LookIn:=xlValues, lookat:=xlWhole, searchOrder:=xlByRows)
        totalhouse1 = .Cells(house.row + 10, "B").Value
        totalhouse3 = .Cells(house.row + 10, "C").Value
        totalhouse5 = .Cells(house.row + 10, "D").Value
        Debug.Print "total house " & totalhouse1
    
        'owner
        wsTables.Cells(30, "X").Value = .Cells(house.row + 11, "B").Value
        wsTables.Cells(31, "X").Value = .Cells(house.row + 11, "C").Value
        wsTables.Cells(32, "X").Value = .Cells(house.row + 11, "D").Value
        'rental
        wsTables.Cells(30, "Y").Value = .Cells(house.row + 12, "B").Value
        wsTables.Cells(31, "Y").Value = .Cells(house.row + 12, "C").Value
        wsTables.Cells(32, "Y").Value = .Cells(house.row + 12, "D").Value

'        'owner
'        wsTables.Cells(30, "W").Value = (.Value / totalhouse1)
'        wsTables.Cells(31, "W").Value = (.range("D94").Value / totalhouse3)
'        wsTables.Cells(32, "W").Value = (.range("E94").Value / totalhouse5)
'        'rental
'        wsTables.Cells(30, "X").Value = (.range("C95").Value / totalhouse1)
'        wsTables.Cells(31, "X").Value = (.range("D95").Value / totalhouse3)
'        wsTables.Cells(32, "X").Value = (.range("E95").Value / totalhouse5)
    End With
    
    'Close the data workbook
    dataWB.Close SaveChanges:=False
    
End Sub
