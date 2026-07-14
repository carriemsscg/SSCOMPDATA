Attribute VB_Name = "listSHape"
Sub ListShapesWithTypes()
    Dim ws As Worksheet
    Dim shp As Shape
    Set ws = ActiveSheet  ' Change if needed

    For Each shp In ws.Shapes
        Debug.Print "Shape Name: " & shp.name & " | Type: " & shp.Type
    Next shp
End Sub

