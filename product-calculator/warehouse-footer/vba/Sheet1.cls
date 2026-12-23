Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Excel.Range, Cancel As Boolean)
    If Not Intersect(Target, Union(Module1.EntryRange("PC_EntryNames"), Module1.EntryRange("PC_EntryCodes"))) Is Nothing Then
        Cancel = True
        Module1.SearchProducts
    End If
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim affected As Range, cell As Range, oldEvents As Boolean
    Set affected = Intersect(Target, Module1.EntryRange("PC_EntryNames"))
    If affected Is Nothing Then Exit Sub
    oldEvents = Application.EnableEvents
    On Error GoTo Done
    Application.EnableEvents = False
    For Each cell In affected.Cells
        If Not IsError(cell.Value2) Then
            If Len(Trim$(CStr(cell.Value2))) = 0 Then Module1.ClearProductInputs cell.Row
        End If
        Module1.ResetVisibleCode cell.Row
    Next cell
    Me.Calculate
Done:
    Application.EnableEvents = oldEvents
End Sub
