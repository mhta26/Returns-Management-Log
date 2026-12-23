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
    UnlockAllSheets
    RefreshCatalog
    Module1.BindButton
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


Public Sub UnlockAllSheets()
    Dim ws As Worksheet, i As Long
    For Each ws In Me.Worksheets
        ws.Unprotect
        ws.Cells.Locked = False
        ws.EnableSelection = xlNoRestrictions
        For i = ws.Shapes.Count To 1 Step -1
            If Left$(ws.Shapes(i).Name, 11) = "pcStructure" Then ws.Shapes(i).Delete
        Next i
    Next ws
End Sub
