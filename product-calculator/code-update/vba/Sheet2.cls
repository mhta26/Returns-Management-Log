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
    Dim affected As Range, area As Range, rowRange As Range, r As Long, lastRow As Long, oldEvents As Boolean
    lastRow = Application.Max(5, Me.Cells(Me.Rows.Count, 1).End(xlUp).Row, Me.Cells(Me.Rows.Count, 2).End(xlUp).Row)
    Set affected = Intersect(Target, Me.Range("A5:E" & lastRow))
    If affected Is Nothing Then Exit Sub
    oldEvents = Application.EnableEvents
    On Error GoTo Done
    Application.EnableEvents = False
    For Each area In affected.Areas
        For Each rowRange In area.Rows
            r = rowRange.Row
            If Len(Trim$(CStr(Me.Cells(r, 1).Value2))) > 0 Then
                If Not Me.Cells(r, 6).HasFormula And Len(CStr(Me.Cells(r, 6).Value2)) = 0 Then
                    Me.Cells(r, 6).Formula = "=IF(OR(C" & r & "="""",D" & r & "=""""),"""",C" & r & "*D" & r & ")"
                    Me.Cells(r, 6).Locked = True
                End If
                If Not Me.Cells(r, 7).HasFormula And Len(CStr(Me.Cells(r, 7).Value2)) = 0 Then
                    Me.Cells(r, 7).Formula = "=IF(OR(E" & r & "="""",C" & r & "="""",C" & r & "=0),"""",E" & r & "/C" & r & ")"
                    Me.Cells(r, 7).Locked = True
                End If
                If Not Me.Cells(r, 8).HasFormula And Len(CStr(Me.Cells(r, 8).Value2)) = 0 Then
                    Me.Cells(r, 8).Formula = "=IF(OR(E" & r & "="""",F" & r & "="""",F" & r & "=0),"""",E" & r & "/F" & r & ")"
                    Me.Cells(r, 8).Locked = True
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
