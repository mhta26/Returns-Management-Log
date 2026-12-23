Attribute VB_Name = "Sheet2"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim affected As Range, area As Range, rowRange As Range, r As Long, oldEvents As Boolean, lastRow As Long, firstRow As Long
    Dim codeCol As Long, nameCol As Long, boxCol As Long, pieceCol As Long, totalCol As Long, priceCol As Long, boxPriceCol As Long, piecePriceCol As Long
    Dim boxRef As String, pieceRef As String, totalRef As String, priceRef As String
    oldEvents = Application.EnableEvents
    On Error GoTo Done
    codeCol = Module1.EntryRange("PC_Codes").Column
    nameCol = Module1.EntryRange("PC_Names").Column
    boxCol = Module1.EntryRange("PC_BoxCounts").Column
    pieceCol = Module1.EntryRange("PC_PieceCounts").Column
    totalCol = Module1.EntryRange("PC_TotalPieces").Column
    priceCol = Module1.EntryRange("PC_CartonPrices").Column
    boxPriceCol = Module1.EntryRange("PC_BoxPrices").Column
    piecePriceCol = Module1.EntryRange("PC_UnitPrices").Column
    firstRow = Module1.EntryRange("PC_CatalogHeader").Row + 1
    lastRow = Application.Max(firstRow, Me.Cells(Me.Rows.Count, codeCol).End(xlUp).Row, Me.Cells(Me.Rows.Count, nameCol).End(xlUp).Row)
    Set affected = Intersect(Target, Me.Range(Me.Cells(firstRow, 1), Me.Cells(lastRow, Me.UsedRange.Columns.Count)))
    If affected Is Nothing Then Exit Sub
    Application.EnableEvents = False
    For Each area In affected.Areas
        For Each rowRange In area.Rows
            r = rowRange.Row
            If Len(Trim$(CStr(Me.Cells(r, codeCol).Value2))) > 0 Then
                boxRef = Me.Cells(r, boxCol).Address(False, False)
                pieceRef = Me.Cells(r, pieceCol).Address(False, False)
                totalRef = Me.Cells(r, totalCol).Address(False, False)
                priceRef = Me.Cells(r, priceCol).Address(False, False)
                If Not Me.Cells(r, totalCol).HasFormula And Len(CStr(Me.Cells(r, totalCol).Value2)) = 0 Then
                    Me.Cells(r, totalCol).Formula = "=IF(OR(" & boxRef & "=""""," & pieceRef & "=""""),""""," & boxRef & "*" & pieceRef & ")"
                    Me.Cells(r, totalCol).Locked = True
                End If
                If Not Me.Cells(r, boxPriceCol).HasFormula And Len(CStr(Me.Cells(r, boxPriceCol).Value2)) = 0 Then
                    Me.Cells(r, boxPriceCol).Formula = "=IF(OR(" & priceRef & "=""""," & boxRef & "=""""," & boxRef & "=0),""""," & priceRef & "/" & boxRef & ")"
                    Me.Cells(r, boxPriceCol).Locked = True
                End If
                If Not Me.Cells(r, piecePriceCol).HasFormula And Len(CStr(Me.Cells(r, piecePriceCol).Value2)) = 0 Then
                    Me.Cells(r, piecePriceCol).Formula = "=IF(OR(" & priceRef & "=""""," & totalRef & "=""""," & totalRef & "=0),""""," & priceRef & "/" & totalRef & ")"
                    Me.Cells(r, piecePriceCol).Locked = True
                End If
            End If
        Next rowRange
    Next area
    ThisWorkbook.RefreshCatalog
    Me.Calculate
    Sheet1.Calculate
Done:
    Application.EnableEvents = oldEvents
End Sub
