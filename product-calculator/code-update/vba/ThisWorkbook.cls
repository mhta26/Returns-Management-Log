Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Workbook_Open()
    EnableFormulaProtection
    Module1.BindButton
End Sub

Public Sub EnableFormulaProtection()
    Dim ws As Worksheet
    For Each ws In Me.Worksheets
        ws.Protect DrawingObjects:=False, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True, AllowFiltering:=True
        ws.EnableSelection = xlNoRestrictions
    Next ws
End Sub
