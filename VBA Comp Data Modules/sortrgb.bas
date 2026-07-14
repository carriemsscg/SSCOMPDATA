Attribute VB_Name = "sortrgb"
Sub genRGBSort()
Attribute genRGBSort.VB_ProcData.VB_Invoke_Func = " \n14"
'
' genRGBSort Macro
'
    Range("A1:I25").Select
    Range("I25").Activate
    ActiveWorkbook.Worksheets("Color Codes").Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("Color Codes").Sort.SortFields.Add2 key:=Range( _
        "D2:D25"), SortOn:=xlSortOnValues, Order:=xlAscending, CustomOrder:="PM" _
        , DataOption:=xlSortNormal
    With ActiveWorkbook.Worksheets("Color Codes").Sort
        .SetRange Range("A1:I25")
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
End Sub
