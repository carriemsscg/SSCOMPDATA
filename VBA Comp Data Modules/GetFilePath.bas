Attribute VB_Name = "GetFilePath"
Option Explicit
Function GetPath(Optional ByVal fileTypes As String = "*.xlsx;*.kml", _
                        Optional ByVal typeDescription As String = "Excel Files or KML Files", _
                        Optional ByVal title As String = "Select File", _
                        Optional ByVal initialPath As String = "C:\Users\marketingtemp\Self-Storage Consulting Group, LLC\Market and Feasibility Studies - Documents\Client Info") As String
    
    Dim fd As FileDialog
    Dim filePath As String
    
    ' Specify the path to the Executive Summary file
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    With fd
        .title = title
        .Filters.Clear
        .Filters.Add typeDescription, fileTypes
'        .Filters.Add "All Files", "*.*"
        .AllowMultiSelect = False
        .InitialFileName = initialPath
        
        If .Show = -1 Then ' If user selects file
           GetPath = .SelectedItems(1) ' Get the selected file path
        Else
            MsgBox "No file selected.", vbExclamation
            Exit Function
        End If
    End With
    
End Function

