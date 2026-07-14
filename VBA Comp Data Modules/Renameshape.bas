Attribute VB_Name = "Renameshape"
Sub Renameshape()
    Dim ws As Worksheet
    Dim shp As Shape
    Set ws = ActiveSheet  ' Ensure this is the correct sheet

    On Error Resume Next
    Set shp = ws.Shapes("DudeRenamed")
    On Error GoTo 0

    If Not shp Is Nothing Then
        shp.name = "Dude"  ' Change to a new name
        MsgBox "Shape renamed to " & shp.name
    Else
        MsgBox "'Dude' shape not found"
    End If
End Sub

