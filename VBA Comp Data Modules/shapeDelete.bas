Attribute VB_Name = "shapeDelete"
Sub DeleteShape()
    Dim ws As Worksheet
    Dim shp As Shape
    Set ws = ActiveSheet  ' Change to the correct sheet if needed

    On Error Resume Next
    Set shp = ws.Shapes("Dude_old")  ' Replace "Dude" with the shape name
    On Error GoTo 0

    If Not shp Is Nothing Then
        shp.Delete
        MsgBox "'Dude' shape deleted!"
    Else
        MsgBox "Shape 'Dude' not found!"
    End If
End Sub
