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
    Module1.CreateStructureTools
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
        ws.Protect DrawingObjects:=False, Contents:=True, Scenarios:=False, UserInterfaceOnly:=True, AllowFormattingCells:=True, AllowFormattingRows:=True, AllowFormattingColumns:=True, AllowInsertingRows:=True, AllowInsertingColumns:=True, AllowDeletingRows:=True, AllowDeletingColumns:=True, AllowFiltering:=True
        ws.EnableSelection = xlNoRestrictions
    Next ws
End Sub

Public Sub RefreshCatalog()
    Dim lastRow As Long, firstRow As Long, names As Variant, i As Long, field As Range, codes As Range
    On Error GoTo Done
    Set codes = Me.Names("PC_Codes").RefersToRange
    firstRow = codes.Row
    lastRow = Sheet2.Cells(Sheet2.Rows.Count, codes.Column).End(xlUp).Row
    If lastRow < firstRow Then lastRow = firstRow
    names = Array("PC_Codes", "PC_Names", "PC_CartonPrices", "PC_BoxPrices", "PC_UnitPrices", "PC_BoxCounts", "PC_PieceCounts", "PC_TotalPieces")
    For i = 0 To UBound(names)
        Set field = Me.Names(CStr(names(i))).RefersToRange
        Me.Names.Add Name:=CStr(names(i)), RefersTo:="='" & Replace(Sheet2.Name, "'", "''") & "'!" & Sheet2.Range(Sheet2.Cells(firstRow, field.Column), Sheet2.Cells(lastRow, field.Column)).Address
    Next i
Done:
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim formulas As Range
    On Error Resume Next
    Set formulas = Target.SpecialCells(xlCellTypeFormulas)
    If Not formulas Is Nothing Then formulas.Locked = True
    On Error GoTo 0
End Sub
