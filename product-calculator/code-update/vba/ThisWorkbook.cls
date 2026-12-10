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
    RefreshCatalog
    Module1.BindButton
End Sub

Public Sub EnableFormulaProtection()
    Dim ws As Worksheet, formulas As Range
    For Each ws In Me.Worksheets
        ws.Unprotect
        ws.Cells.Locked = False
        Set formulas = Nothing
        On Error Resume Next
        Set formulas = ws.Cells.SpecialCells(xlCellTypeFormulas)
        On Error GoTo 0
        If Not formulas Is Nothing Then formulas.Locked = True
        ws.Protect DrawingObjects:=False, Contents:=True, Scenarios:=False, UserInterfaceOnly:=True, AllowFormattingCells:=True, AllowFormattingRows:=True, AllowFormattingColumns:=True, AllowInsertingRows:=True, AllowFiltering:=True
        ws.EnableSelection = xlNoRestrictions
    Next ws
End Sub

Public Sub RefreshCatalog()
    Dim lastRow As Long, names As Variant, columns As Variant, i As Long, catalog As String
    lastRow = Sheet2.Cells(Sheet2.Rows.Count, 1).End(xlUp).Row
    If lastRow < 5 Then lastRow = 5
    names = Array("PC_Codes", "PC_Names", "PC_CartonPrices", "PC_BoxPrices", "PC_UnitPrices")
    columns = Array("A", "B", "E", "G", "H")
    catalog = "'" & Replace(Sheet2.Name, "'", "''") & "'!"
    For i = 0 To 4
        Me.Names.Add Name:=CStr(names(i)), RefersTo:="=" & catalog & "$" & columns(i) & "$5:$" & columns(i) & "$" & CStr(lastRow)
    Next i
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim formulas As Range
    On Error Resume Next
    Set formulas = Target.SpecialCells(xlCellTypeFormulas)
    If Not formulas Is Nothing Then formulas.Locked = True
    On Error GoTo 0
End Sub
