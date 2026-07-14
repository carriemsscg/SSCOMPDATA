VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} EnterMeasure 
   Caption         =   "Add Facility Measurements"
   ClientHeight    =   5370
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5085
   OleObjectBlob   =   "EnterMeasure.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "EnterMeasure"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

' Form-scoped references (safer than repeatedly resolving)
Private wsMeasure As Worksheet
Private wsComps As Worksheet
Private wsTypes As Worksheet
Private tbl As ListObject

' These are assumed to exist in your project already (based on your original code):
'   clickedCell As Range   ' points at current facility row (Comps sheet)
'   idValCell  As Range    ' should point to Comps column A on that same row
'   idVal      As Variant  ' current ID value

Private Sub UserForm_Initialize()
    ReloadForm
End Sub
' --- Main UI refresh ---
Private Sub ReloadForm()
    Set wsMeasure = ThisWorkbook.Worksheets("Measure")
    Set wsComps = ThisWorkbook.Worksheets("Comps")
    Set wsTypes = ThisWorkbook.Worksheets("Unit Types")
    Set tbl = wsMeasure.ListObjects("tblMeasure")

    EnsureCurrentFacilityContext
    LoadFacilityHeaderFromComps
    PopulateUnitTypes

    ' Reset entry fields
    SFBox.Value = vbNullString
    FloorsBox.Value = 1
    multipleBox.Value = 1

    UnitTypeBox.SetFocus
End Sub
' Ensure clickedCell/idValCell/idVal point to the current Comps row
Private Sub EnsureCurrentFacilityContext()

    Dim f As Range
    Dim tbl As ListObject
    Dim idCol As ListColumn

    Set tbl = wsComps.ListObjects("compsTbl")
    Set idCol = tbl.ListColumns("Facility ID")

    ' If clickedCell isn't set, try to rebuild from existing context
    If clickedCell Is Nothing Then
        
        If Not idValCell Is Nothing Then
            Set clickedCell = idValCell
            
        ElseIf Len(Trim$(CStr(idVal))) > 0 Then
            ' Find ID inside the table column
            Set f = idCol.DataBodyRange.find(What:=idVal, LookIn:=xlValues, LookAt:=xlWhole)
            If Not f Is Nothing Then Set clickedCell = f
            
        End If
    End If

    ' Fallback: first data row in the table column
    If clickedCell Is Nothing Then
        Set clickedCell = idCol.DataBodyRange.Cells(1, 1)
    End If

    ' Normalize everything to the same column (table-based, not column M hardcoded)
    Set idValCell = clickedCell
    idVal = idValCell.Value

End Sub
' Pull the label + ID from Comps same row
Private Sub LoadFacilityHeaderFromComps()
    facilityLabelbox.Caption = _
        wsComps.Cells(clickedCell.row, 2).Value & vbNewLine & _
        wsComps.Cells(clickedCell.row, 3).Value

    IDBox.Value = wsComps.Cells(clickedCell.row, 1).Value
End Sub
' Load Unit Types into dropdown (clears first so no duplicates)
Private Sub PopulateUnitTypes()
    Dim lastrow As Long, i As Long, v As String

    With UnitTypeBox
        .Clear
        lastrow = wsTypes.Cells(wsTypes.Rows.count, "E").End(xlUp).row

        For i = 2 To lastrow
            v = Trim$(CStr(wsTypes.Cells(i, "E").Value))
            If Len(v) > 0 Then .AddItem v
        Next i
    End With
End Sub
' --- Helpers ---
Private Function GetRepeatCount() As Long
    Dim v As Variant
    v = multipleBox.Value

    If IsNumeric(v) Then
        GetRepeatCount = CLng(v)
    Else
        GetRepeatCount = 1
    End If

    If GetRepeatCount < 1 Then GetRepeatCount = 1
End Function
Private Function HasRequiredInputs() As Boolean
    HasRequiredInputs = (Len(Trim$(UnitTypeBox.Value)) > 0 And Len(Trim$(SFBox.Value)) > 0)
End Function
Private Sub AddMeasureRows(ByVal copies As Long)
    Dim n As Long
    Dim newRow As ListRow

    For n = 1 To copies
        Set newRow = tbl.ListRows.Add
        With newRow.Range
            .Cells(1, tbl.ListColumns("Facility ID").Index).Value = idVal
            .Cells(1, tbl.ListColumns("Unit Type").Index).Value = UnitTypeBox.Value
            .Cells(1, tbl.ListColumns("SF").Index).Value = SFBox.Value
            .Cells(1, tbl.ListColumns("Floors").Index).Value = FloorsBox.Value
        End With
    Next n
End Sub
' --- Buttons ---
Private Sub btnEnter_Click()
    On Error GoTo CleanFail

    If Not HasRequiredInputs() Then Exit Sub
    
    AddMeasureRows GetRepeatCount()

    ReloadForm
    Exit Sub

CleanFail:
    MsgBox "EnterMeasure: couldn't add row(s)." & vbCrLf & _
           "Error " & Err.Number & " - " & Err.Description, vbExclamation
End Sub
Private Sub btnNext_Click()
    On Error GoTo CleanFail

    ' Save current entries if present
    If HasRequiredInputs() Then
        AddMeasureRows GetRepeatCount()
    End If

    ' Move to next facility row in Comps
    Set clickedCell = clickedCell.offset(1, 0)

    If Len(Trim$(CStr(clickedCell.Value))) = 0 Then
        MsgBox "No more facilities found in Facility ID.", vbInformation
        Unload Me
        Exit Sub
    End If

    ' Update ID context and reload
    Set idValCell = clickedCell
    idVal = idValCell.Value

    ReloadForm
    IDBox.SetFocus
    Exit Sub

CleanFail:
    MsgBox "EnterMeasure: couldn't move to next facility." & vbCrLf & _
           "Error " & Err.Number & " - " & Err.Description, vbExclamation
End Sub

Private Sub Closebtn_Click()
    Unload Me
End Sub

