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
    If Not Intersect(Target, Me.Range("B6:C30")) Is Nothing Then
        Cancel = True
        Module1.SearchProducts
    End If
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim affected As Range, cell As Range, oldEvents As Boolean, catalog As String, rowText As String
    Set affected = Intersect(Target, Me.Range("C6:C30"))
    If affected Is Nothing Then Exit Sub
    oldEvents = Application.EnableEvents
    On Error GoTo Done
    Application.EnableEvents = False
    catalog = "'" & Replace(Sheet2.Name, "'", "''") & "'!"
    For Each cell In affected.Cells
        rowText = CStr(cell.Row)
        Me.Cells(cell.Row, 2).NumberFormat = "General"
        Me.Cells(cell.Row, 2).Formula = "=IF(OR(C" & rowText & "="""",N($P" & rowText & ")<1),"""",IFERROR(INDEX(" & catalog & "$A$5:$A$266,$P" & rowText & ")&"""",""""))"
    Next cell
    Me.Calculate
Done:
    Application.EnableEvents = oldEvents
End Sub
