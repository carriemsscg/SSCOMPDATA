VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UpdateMeasure 
   Caption         =   "Update Facility Measurements"
   ClientHeight    =   6270
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5220
   OleObjectBlob   =   "UpdateMeasure.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UpdateMeasure"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private wsMeasure As Worksheet
Private wsTypes As Worksheet
Private wsComps As Worksheet
Private tbl As ListObject, compsTable As ListObject

' Assumed to exist (already in your project):
'   enterRow As Long   ' absolute worksheet row inside tblMeasure
Private Sub UserForm_Initialize()
    Set wsMeasure = ThisWorkbook.Worksheets("Measure")
    Set wsTypes = ThisWorkbook.Worksheets("Unit Types")
    Set tbl = wsMeasure.ListObjects("tblMeasure")
    Set wsComps = ThisWorkbook.Worksheets("Comps")
    Set compsTable = wsComps.ListObjects("compsTbl")
    
    LoadCurrentRow
End Sub
' ---------------------------
' Core loader
' ---------------------------
Private Sub LoadCurrentRow()
    Dim idVal As Variant

    If enterRow <= 0 Then
        MsgBox "Invalid measure row.", vbCritical
        Unload Me
        Exit Sub
    End If
    
    IDBox.Value = wsMeasure.Cells(enterRow, tbl.ListColumns("ID").Range.Column).Value
    idVal = wsMeasure.Cells(enterRow, tbl.ListColumns("Facility ID").Range.Column).Value
    
    ' Label (if you want it)
    Dim row As Range
    Set row = compsTable.ListColumns("Facility ID").DataBodyRange.find(What:=idVal, LookIn:=xlValues, LookAt:=xlWhole)
    facilityLabelbox.Caption = wsComps.Cells(row.row, 2).Value & vbNewLine & _
        wsComps.Cells(row.row, 3).Value

    PopulateUnitTypes

    ' Load values from the current row
    UnitTypeBox.Value = wsMeasure.Cells(enterRow, tbl.ListColumns("Unit Type").Range.Column).Value
    SFBox.Value = wsMeasure.Cells(enterRow, tbl.ListColumns("SF").Range.Column).Value

    If wsMeasure.Cells(enterRow, tbl.ListColumns("Floors").Range.Column).Value = "" Then
        FloorsBox.Value = 1
    Else
        FloorsBox.Value = wsMeasure.Cells(enterRow, tbl.ListColumns("Floors").Range.Column).Value
    End If

    SFBox.SetFocus
End Sub

' ---------------------------
' Helpers
' ---------------------------
Private Sub PopulateUnitTypes()
    Dim lastrow As Long, i As Long, v As String

    UnitTypeBox.Clear
    lastrow = wsTypes.Cells(wsTypes.Rows.count, "E").End(xlUp).row

    For i = 2 To lastrow
        v = Trim$(CStr(wsTypes.Cells(i, "E").Value))
        If Len(v) > 0 Then UnitTypeBox.AddItem v
    Next i
End Sub

Private Function HasRequiredInputs() As Boolean
    HasRequiredInputs = _
        Len(Trim$(UnitTypeBox.Value)) > 0 And _
        Len(Trim$(SFBox.Value)) > 0
End Function

' ---------------------------
' Write logic
' ---------------------------
Private Sub SaveCurrentRow()
    With wsMeasure
        .Cells(enterRow, tbl.ListColumns("Unit Type").Range.Column).Value = UnitTypeBox.Value
        .Cells(enterRow, tbl.ListColumns("SF").Range.Column).Value = SFBox.Value
        .Cells(enterRow, tbl.ListColumns("Floors").Range.Column).Value = FloorsBox.Value
    End With
End Sub

' ---------------------------
' Buttons
' ---------------------------
Private Sub btnEnter_Click()
    If Not HasRequiredInputs Then Exit Sub

    SaveCurrentRow
    LoadCurrentRow
End Sub

Private Sub btnNext_Click()
    If HasRequiredInputs Then
        SaveCurrentRow
    End If

    ' Move to next Measure row
    enterRow = enterRow + 1

    Dim newRow As ListRow

    If enterRow > tbl.Range.Rows(tbl.Range.Rows.count).row Then
        Set newRow = tbl.ListRows.Add
    
        ' Copy ID from previous row
        newRow.Range(1, 6).Value = wsMeasure.Cells(enterRow - 1, 6).Value
    End If

    ' ID for new rows must already exist or be assigned upstream
    LoadCurrentRow
End Sub
Private Sub Closebtn_Click()
    Unload Me
End Sub



