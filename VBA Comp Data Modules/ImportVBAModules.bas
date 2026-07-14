Attribute VB_Name = "ImportVBAModules"
Option Explicit
Sub BatchImportVBA()
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim importPath As String
    
    ' Set folder where all exported files are stored
    importPath = "C:\Users\SSUser\Documents\VBA Comp Data Modules" ' <-- change this path
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(importPath)
    
    ' Loop through every file in the folder
    For Each file In folder.Files
        ' Only import .bas, .cls, and .frm
        If LCase(fso.GetExtensionName(file.name)) = "bas" Or _
           LCase(fso.GetExtensionName(file.name)) = "cls" Or _
           LCase(fso.GetExtensionName(file.name)) = "frm" Then
           
           ThisWorkbook.VBProject.VBComponents.Import file.Path
        End If
    Next file
    
    MsgBox "All modules, classes, and forms imported!"
End Sub

