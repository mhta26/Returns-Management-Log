Attribute VB_Name = "Module1"
Option Explicit
Private Searching As Boolean
#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hwnd As LongPtr, ByVal text As LongPtr, ByVal title As LongPtr, ByVal flags As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hwnd As Long, ByVal text As Long, ByVal title As Long, ByVal flags As Long) As Long
#End If

Public Function U(ByVal encoded As String) As String
    Dim part As Variant
    For Each part In Split(encoded, " ")
        If Len(part) > 0 Then U = U & ChrW(CLng("&H" & part))
    Next part
End Function

Public Function Caption(ByVal id As Long) As String
    Select Case id
    Case 1: Caption = U("0628 062D 062B 0020 0627 0644 0623 0635 0646 0627 0641")
    Case 2: Caption = U("0627 0643 062A 0628 0020 062C 0632 0621 064B 0627 0020 0645 0646 0020 0627 0633 0645 0020 0627 0644 0635 0646 0641 0020 0623 0648 0020 0627 0644 0643 0648 062F " & _
            "060C 0020 062B 0645 0020 0627 062E 062A 0631 0020 0627 0644 0646 062A 064A 062C 0629 0020 0648 0627 0636 063A 0637 0020 0625 062F 0631 0627 062C 002E")
    Case 3: Caption = U("0625 062F 0631 0627 062C 0020 0627 0644 0635 0646 0641")
    Case 4: Caption = U("0625 0644 063A 0627 0621")
    Case 5: Caption = U("0639 062F 062F 0020 0627 0644 0646 062A 0627 0626 062C 003A 0020")
    Case 6: Caption = U("0644 0627 0020 062A 0648 062C 062F 0020 0623 0635 0646 0627 0641 0020 0645 0637 0627 0628 0642 0629 002E")
    Case 7: Caption = U("0627 0633 0645 0020 0627 0644 0645 0646 062A 062C")
    Case 8: Caption = U("0627 0644 0643 0648 062F")
    Case 9: Caption = U("0639 0644 0628 002F 0643 0631 062A 0648 0646")
    Case 10: Caption = U("062D 0628 0627 062A 002F 0639 0644 0628 0629")
    Case 11: Caption = U("0625 062C 0645 0627 0644 064A 0020 0627 0644 062D 0628 0627 062A")
    Case 12: Caption = U("0633 0639 0631 0020 0627 0644 0643 0631 062A 0648 0646")
    Case 13: Caption = U("0633 0639 0631 0020 0627 0644 0639 0644 0628 0629")
    Case 14: Caption = U("0633 0639 0631 0020 0627 0644 062D 0628 0629")
    Case 15: Caption = U("0644 0645 0020 064A 064F 062F 062E 0644 0020 0627 0644 0633 0639 0631")
    Case 16: Caption = U("062D 062F 062F 0020 0635 0641 064B 0627 0020 0645 0646 0020 0036 0020 0625 0644 0649 0020 0033 0030 0020 0644 0627 0633 062A 0628 062F 0627 0644 0020 0635 0646 " & _
            "0641 0647 060C 0020 0623 0648 0020 0623 0641 0631 063A 0020 0623 062D 062F 0020 0627 0644 0635 0641 0648 0641 0020 0644 0625 0636 0627 0641 0629 0020 0635 0646 " & _
            "0641 0020 062C 062F 064A 062F 002E")
    Case 17: Caption = U("0633 064A 064F 0633 062A 0628 062F 0644 0020 0627 0644 0635 0646 0641 0020 0641 064A 0020 0627 0644 0635 0641 0020")
    Case 18: Caption = U("0020 0645 0639 0020 0627 0644 0625 0628 0642 0627 0621 0020 0639 0644 0649 0020 0627 0644 0643 0645 064A 0627 062A 0020 0648 0627 0644 062E 0635 0645 0020 0648 " & _
            "062A 0627 0631 064A 062E 0020 0627 0644 0627 0646 062A 0647 0627 0621 0020 0648 0627 0644 0645 0644 0627 062D 0638 0627 062A 002E 0020 0647 0644 0020 062A 0631 " & _
            "064A 062F 0020 0627 0644 0645 062A 0627 0628 0639 0629 061F")
    Case 19: Caption = U("062A 0639 0630 0631 0020 0625 0643 0645 0627 0644 0020 0627 0644 0628 062D 062B 0020 0623 0648 0020 0625 062F 0631 0627 062C 0020 0627 0644 0635 0646 0641 002E")
    Case 20: Caption = U("0627 0644 0635 0646 0641 0020 0627 0644 0645 062D 062F 062F 0020 0644 0645 0020 064A 0639 062F 0020 0645 062A 0627 062D 064B 0627 002E 0020 0627 0641 062A 062D " & _
            "0020 0627 0644 0628 062D 062B 0020 0645 062C 062F 062F 064B 0627 002E")
    Case 21: Caption = U("0635 0641 0020 0627 0644 0625 062F 0631 0627 062C 003A 0020")
    Case 22: Caption = U("0627 0644 0633 0639 0631 0020 063A 064A 0631 0020 0645 062F 062E 0644 0020 0641 064A 0020 0627 0644 062F 0644 064A 0644 002E 0020 064A 0645 0643 0646 0643 0020 " & _
            "0625 062F 062E 0627 0644 0647 0020 0641 064A 0020 0639 0645 0648 062F 0020 0633 0639 0631 0020 0627 0644 0643 0631 062A 0648 0646 0020 0627 0644 0623 0633 0627 " & _
            "0633 064A 0020 0644 064A 064F 062D 0633 0628 0020 0633 0639 0631 0020 0627 0644 0639 0644 0628 0629 0020 0648 0627 0644 062D 0628 0629 002E")
    Case 23: Caption = U("0633 064A 064F 062F 0631 062C 0020 0627 0644 0635 0646 0641 0020 0641 064A 0020 0627 0644 0635 0641 0020 0627 0644 0645 062D 062F 062F 060C 0020 0648 062A 064F " & _
            "062D 0633 0628 0020 0642 064A 0645 0020 0627 0644 0643 0645 064A 0627 062A 0020 062D 0633 0628 0020 0627 0644 0623 0633 0639 0627 0631 0020 0627 0644 0645 0648 " & _
            "062C 0648 062F 0629 0020 0641 064A 0020 0627 0644 062F 0644 064A 0644 002E")
    End Select
End Function

Private Function Alert(ByVal text As String, Optional ByVal flags As Long = 0) As Long
    Dim title As String
    title = Caption(1)
    Alert = MessageBoxW(Application.hwnd, StrPtr(text), StrPtr(title), flags Or &H180000)
End Function

Public Function Normalize(ByVal text As String) As String
    Dim i As Long
    text = LCase$(Trim$(Replace(text, ChrW(160), " ")))
    For i = 0 To 9
        text = Replace(text, ChrW(1632 + i), CStr(i))
        text = Replace(text, ChrW(1776 + i), CStr(i))
    Next i
    text = Replace(text, ChrW(1571), ChrW(1575))
    text = Replace(text, ChrW(1573), ChrW(1575))
    text = Replace(text, ChrW(1570), ChrW(1575))
    text = Replace(text, ChrW(1609), ChrW(1610))
    text = Replace(text, ChrW(1577), ChrW(1607))
    text = Replace(text, ChrW(1600), "")
    For i = 1611 To 1618
        text = Replace(text, ChrW(i), "")
    Next i
    Normalize = text
End Function

Public Function Display(ByVal value As Variant, Optional ByVal price As Boolean = False) As String
    If IsError(value) Then Exit Function
    If IsEmpty(value) Or Len(CStr(value)) = 0 Then
        If price Then Display = Caption(15)
    ElseIf price And IsNumeric(value) Then
        Display = Format$(CDbl(value), "#,##0.00")
    Else
        Display = CStr(value)
    End If
End Function

Public Sub BindButton()
    On Error Resume Next
    With Sheet1.Shapes("btnProductSearch")
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Module1.SearchProducts"
    End With
    On Error GoTo 0
End Sub

Public Sub SearchProducts()
    Dim destination As Long, r As Long, picked As Long, ChosenCode As String, ChosenName As String
    Dim dialog As SearchWindow, oldEvents As Boolean, errorText As String
    Dim oldName As Variant, oldCode As Variant, backedUp As Boolean
    Dim oldVisibleCode As Variant, oldCodeFormat As Variant, oldCodeLocked As Boolean
    If Searching Then Exit Sub
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    ThisWorkbook.EnableFormulaProtection
    ThisWorkbook.RefreshCatalog
    For r = EntryRange("PC_EntryNames").Row To EntryRange("PC_EntryNames").Row + EntryRange("PC_EntryNames").Rows.Count - 1
        If Not IsError(Sheet1.Cells(r, EntryRange("PC_EntryNames").Column).Value2) Then
            If Len(Trim$(CStr(Sheet1.Cells(r, EntryRange("PC_EntryNames").Column).Value2))) = 0 Then destination = r: Exit For
        End If
    Next r
    If destination = 0 Then Alert Caption(16), vbInformation: Exit Sub
    Searching = True
    Sheet2.Calculate
    Set dialog = New SearchWindow
    dialog.Configure destination
    dialog.Show vbModal
    picked = dialog.ChosenRow
    ChosenCode = dialog.ChosenCode
    ChosenName = dialog.ChosenName
    Unload dialog
    Set dialog = Nothing
    If picked = 0 Then GoTo Done
    If Display(Sheet2.Cells(picked, EntryRange("PC_Codes").Column).Value2) <> ChosenCode Or Display(Sheet2.Cells(picked, EntryRange("PC_Names").Column).Value2) <> ChosenName Then
        Alert Caption(20), vbExclamation: GoTo Done
    End If
    If Len(Display(Sheet1.Cells(destination, EntryRange("PC_EntryNames").Column).Value2)) > 0 Then
        If Display(Sheet1.Cells(destination, EntryRange("PC_EntryKeys").Column).Value2) <> ChosenCode Then
            If Alert(Caption(17) & destination & Caption(18), vbYesNo + vbQuestion) <> vbYes Then GoTo Done
        End If
    End If
    oldName = Sheet1.Cells(destination, EntryRange("PC_EntryNames").Column).Formula
    oldCode = Sheet1.Cells(destination, EntryRange("PC_EntryKeys").Column).Value2
    oldVisibleCode = Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).Formula
    oldCodeFormat = Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).NumberFormat
    oldCodeLocked = Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).Locked
    backedUp = True
    Application.EnableEvents = False
    Sheet1.Cells(destination, EntryRange("PC_EntryKeys").Column).NumberFormat = "@"
    Sheet1.Cells(destination, EntryRange("PC_EntryKeys").Column).Value2 = ChosenCode
    Sheet1.Cells(destination, EntryRange("PC_EntryNames").Column).Value2 = ChosenName
    Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).NumberFormat = "@"
    Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).Value2 = ChosenCode
    Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).Locked = False
    If CStr(Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).Value2) <> ChosenCode Then Err.Raise vbObjectError + 810, "SearchProducts", Caption(20)
    Sheet1.Calculate
    Sheet1.Activate
    Sheet1.Cells(destination, EntryRange("PC_EntryQuantity").Column).Select
Done:
    Application.EnableEvents = oldEvents
    Searching = False
    Exit Sub
Failed:
    errorText = Err.Description
    On Error Resume Next
    If backedUp Then
        Application.EnableEvents = False
        Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).NumberFormat = oldCodeFormat
        Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).Formula = oldVisibleCode
        Sheet1.Cells(destination, EntryRange("PC_EntryCodes").Column).Locked = oldCodeLocked
        Sheet1.Cells(destination, EntryRange("PC_EntryNames").Column).Formula = oldName
        Sheet1.Cells(destination, EntryRange("PC_EntryKeys").Column).Value2 = oldCode
    End If
    If Not dialog Is Nothing Then Unload dialog
    Application.EnableEvents = oldEvents
    Searching = False
    On Error GoTo 0
    Alert Caption(19) & vbCrLf & errorText, vbExclamation
End Sub


Public Function EntryRange(ByVal rangeName As String) As Range
    Set EntryRange = ThisWorkbook.Names(rangeName).RefersToRange
End Function

Public Sub ResetVisibleCode(ByVal r As Long)
    Dim target As Range, nameAddress As String, indexAddress As String
    Set target = Sheet1.Cells(r, EntryRange("PC_EntryCodes").Column)
    nameAddress = Sheet1.Cells(r, EntryRange("PC_EntryNames").Column).Address(False, False)
    indexAddress = Sheet1.Cells(r, EntryRange("PC_EntryIndex").Column).Address(False, False)
    target.NumberFormat = "General"
    target.Formula = "=IF(OR(" & nameAddress & "="""",N(" & indexAddress & ")<1),"""",IFERROR(INDEX(PC_Codes," & indexAddress & ")&"""",""""))"
    target.Locked = True
End Sub

Public Sub InsertTableRow()
    EditTableStructure True, True
End Sub

Public Sub DeleteTableRow()
    EditTableStructure True, False
End Sub

Public Sub InsertTableColumn()
    EditTableStructure False, True
End Sub

Public Sub DeleteTableColumn()
    EditTableStructure False, False
End Sub

Private Sub EditTableStructure(ByVal rowsMode As Boolean, ByVal insertMode As Boolean)
    Dim ws As Worksheet, selected As Range, oldEvents As Boolean, errorText As String
    Dim firstRow As Long, oldLast As Long, added As Long, insertedAt As Long
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set ws = ActiveSheet
    Set selected = Selection
    If Not insertMode Then
        If Alert(StructureCaption(1), vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    End If
    Application.EnableEvents = False
    ws.Unprotect
    If ws Is Sheet1 And rowsMode And insertMode Then
        firstRow = EntryRange("PC_EntryNames").Row
        oldLast = firstRow + EntryRange("PC_EntryNames").Rows.Count - 1
        insertedAt = selected.Row
        added = selected.Rows.Count
    End If
    If rowsMode Then
        If insertMode Then selected.EntireRow.Insert Shift:=xlShiftDown Else selected.EntireRow.Delete
    Else
        If insertMode Then selected.EntireColumn.Insert Shift:=xlShiftToRight Else selected.EntireColumn.Delete
    End If
    If ws Is Sheet1 And rowsMode And insertMode Then
        If insertedAt >= firstRow And insertedAt <= oldLast + 1 Then PrepareInsertedRows firstRow, oldLast, insertedAt, added
    End If
    GoTo Done
Failed:
    errorText = Err.Description
Done:
    On Error Resume Next
    ThisWorkbook.EnableFormulaProtection
    ThisWorkbook.RefreshCatalog
    Application.EnableEvents = oldEvents
    If Len(errorText) > 0 Then Alert errorText, vbExclamation
    On Error GoTo 0
End Sub

Private Function StructureCaption(ByVal id As Long) As String
    StructureCaption = ChrW(&H633) & ChrW(&H64A) & ChrW(&H64F) & ChrW(&H62D) & ChrW(&H630) & ChrW(&H641) & ChrW(&H20) & ChrW(&H627) & ChrW(&H644) & ChrW(&H635) & ChrW(&H641) & ChrW(&H20) & _
        ChrW(&H623) & ChrW(&H648) & ChrW(&H20) & ChrW(&H627) & ChrW(&H644) & ChrW(&H639) & ChrW(&H645) & ChrW(&H648) & ChrW(&H62F) & ChrW(&H20) & ChrW(&H627) & ChrW(&H644) & _
        ChrW(&H645) & ChrW(&H62D) & ChrW(&H62F) & ChrW(&H62F) & ChrW(&H20) & ChrW(&H645) & ChrW(&H639) & ChrW(&H20) & ChrW(&H628) & ChrW(&H64A) & ChrW(&H627) & ChrW(&H646) & _
        ChrW(&H627) & ChrW(&H62A) & ChrW(&H647) & ChrW(&H20) & ChrW(&H648) & ChrW(&H645) & ChrW(&H639) & ChrW(&H627) & ChrW(&H62F) & ChrW(&H644) & ChrW(&H627) & ChrW(&H62A) & _
        ChrW(&H647) & ChrW(&H2E) & ChrW(&H20) & ChrW(&H647) & ChrW(&H644) & ChrW(&H20) & ChrW(&H62A) & ChrW(&H631) & ChrW(&H64A) & ChrW(&H62F) & ChrW(&H20) & ChrW(&H627) & _
        ChrW(&H644) & ChrW(&H645) & ChrW(&H62A) & ChrW(&H627) & ChrW(&H628) & ChrW(&H639) & ChrW(&H629) & ChrW(&H61F)
End Function

Private Sub PrepareInsertedRows(ByVal firstRow As Long, ByVal oldLast As Long, ByVal insertedAt As Long, ByVal added As Long)
    Dim names As Variant, key As Variant, field As Range, r As Long, c As Long, sourceRow As Long, lastColumn As Long, letters As String, totalRow As Long
    names = Array("PC_EntryNames", "PC_EntryCodes", "PC_EntryKeys", "PC_EntryIndex", "PC_EntryQuantity")
    For Each key In names
        Set field = EntryRange(CStr(key))
        ThisWorkbook.Names.Add Name:=CStr(key), RefersTo:="='" & Replace(Sheet1.Name, "'", "''") & "'!" & Sheet1.Range(Sheet1.Cells(firstRow, field.Column), Sheet1.Cells(oldLast + added, field.Column + field.Columns.Count - 1)).Address
    Next key
    sourceRow = insertedAt - 1
    If insertedAt = firstRow Then sourceRow = insertedAt + added
    lastColumn = Sheet1.UsedRange.Column + Sheet1.UsedRange.Columns.Count - 1
    For r = insertedAt To insertedAt + added - 1
        For c = 1 To lastColumn
            If Sheet1.Cells(sourceRow, c).HasFormula Then
                Sheet1.Cells(r, c).FormulaR1C1 = Sheet1.Cells(sourceRow, c).FormulaR1C1
                Sheet1.Cells(r, c).Locked = True
            End If
        Next c
    Next r
    totalRow = oldLast + added + 1
    For c = 1 To lastColumn
        If Sheet1.Cells(totalRow, c).HasFormula Then
            letters = Split(Sheet1.Cells(1, c).Address, "$")(1)
            Sheet1.Cells(totalRow, c).Formula = Replace(CStr(Sheet1.Cells(totalRow, c).Formula), ":" & letters & CStr(oldLast) & ")", ":" & letters & CStr(oldLast + added) & ")")
        End If
    Next c
End Sub

Public Function CatalogData() As Variant
    Dim result() As Variant, fields As Variant, field As Range, i As Long, j As Long, count As Long
    fields = Array("PC_Codes", "PC_Names", "PC_BoxCounts", "PC_PieceCounts", "PC_CartonPrices", "PC_TotalPieces", "PC_BoxPrices", "PC_UnitPrices")
    count = EntryRange("PC_Codes").Rows.Count
    ReDim result(1 To count, 1 To 8)
    For j = 0 To 7
        Set field = EntryRange(CStr(fields(j)))
        For i = 1 To count
            result(i, j + 1) = field.Cells(i, 1).Value2
        Next i
    Next j
    CatalogData = result
End Function

Public Sub CreateStructureTools()
    Dim ws As Worksheet, names As Variant, i As Long, tool As Shape, anchor As Range
    names = Array("InsertTableRow", "DeleteTableRow", "InsertTableColumn", "DeleteTableColumn")
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        For i = 0 To 3
            ws.Shapes("pcStructure" & CStr(i)).Delete
            If ws Is Sheet1 Then Set anchor = ws.Range("R3") Else Set anchor = ws.Range("I3")
            Set tool = ws.Shapes.AddShape(msoShapeRoundedRectangle, anchor.Left, anchor.Top + i * 36, 145, 28)
            tool.Name = "pcStructure" & CStr(i)
            tool.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!Module1." & CStr(names(i))
            tool.Fill.ForeColor.RGB = RGB(30, 58, 95)
            tool.Line.ForeColor.RGB = RGB(158, 185, 207)
            tool.TextFrame.Characters.Text = ToolCaption(i)
            tool.TextFrame.Characters.Font.Name = "Arial"
            tool.TextFrame.Characters.Font.Size = 11
            tool.TextFrame.Characters.Font.Color = vbWhite
            tool.TextFrame.HorizontalAlignment = xlHAlignCenter
            tool.TextFrame.VerticalAlignment = xlVAlignCenter
            tool.DrawingObject.PrintObject = False
        Next i
    Next ws
    On Error GoTo 0
End Sub

Private Function ToolCaption(ByVal id As Long) As String
    Select Case id
    Case 0: ToolCaption = ChrW(&H625) & ChrW(&H636) & ChrW(&H627) & ChrW(&H641) & ChrW(&H629) & ChrW(&H20) & ChrW(&H635) & ChrW(&H641)
    Case 1: ToolCaption = ChrW(&H62D) & ChrW(&H630) & ChrW(&H641) & ChrW(&H20) & ChrW(&H635) & ChrW(&H641)
    Case 2: ToolCaption = ChrW(&H625) & ChrW(&H636) & ChrW(&H627) & ChrW(&H641) & ChrW(&H629) & ChrW(&H20) & ChrW(&H639) & ChrW(&H645) & ChrW(&H648) & ChrW(&H62F)
    Case 3: ToolCaption = ChrW(&H62D) & ChrW(&H630) & ChrW(&H641) & ChrW(&H20) & ChrW(&H639) & ChrW(&H645) & ChrW(&H648) & ChrW(&H62F)
    End Select
End Function
