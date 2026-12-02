Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit
Private PendingNumber As Boolean, InternalSave As Boolean, Adjusting As Boolean
Private PreviousFormula As Variant, PreviousSaved As Boolean
#If VBA7 Then
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hwnd As LongPtr, ByVal text As LongPtr, ByVal title As LongPtr, ByVal flags As Long) As Long
#Else
Private Declare Function MessageBoxW Lib "user32" (ByVal hwnd As Long, ByVal text As Long, ByVal title As Long, ByVal flags As Long) As Long
#End If

Public Sub ShowNotice(ByVal text As String, ByVal title As String)
    MessageBoxW Application.hwnd, StrPtr(text), StrPtr(title), vbInformation Or &H180000
End Sub

Private Sub Notice(ByVal text As String)
    Dim title As String
    title = Module1.ArabicText(400)
    MessageBoxW Application.hwnd, StrPtr(text), StrPtr(title), vbExclamation Or &H180000
End Sub

Private Sub Workbook_Open()
    ' Increment only for explicit saves, not continuous cloud AutoSave.
    On Error Resume Next
    CallByName Me, "AutoSaveOn", VbLet, False
    Sheet1.Calculate
    FitAmountRow
    On Error GoTo 0
End Sub

Public Function NextVoucher(ByVal current As String) As String
    Dim i As Long, digits As String, prefix As String, n As Variant
    current = Trim$(Module1.LatinDigits(current))
    i = Len(current)
    Do While i > 0
        If Mid$(current, i, 1) < "0" Or Mid$(current, i, 1) > "9" Then Exit Do
        i = i - 1
    Loop
    digits = Mid$(current, i + 1)
    prefix = Left$(current, i)
    If Len(digits) = 0 Then Err.Raise vbObjectError + 710, "NextVoucher", Module1.ArabicText(402)
    n = CDec(digits)
    If n >= 2147483647@ Then Err.Raise vbObjectError + 711, "NextVoucher", Module1.ArabicText(403)
    NextVoucher = prefix & Format$(CLng(n) + 1, String$(Len(digits), "0"))
End Function

Private Sub PrepareNumber()
    Dim nextValue As String, oldEvents As Boolean, number As Long, description As String
    PreviousFormula = Sheet1.Range("C4").Formula
    PreviousSaved = Me.Saved
    nextValue = NextVoucher(CStr(Sheet1.Range("C4").Value2))
    PendingNumber = True
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    Application.EnableEvents = False
    Sheet1.Range("C4").NumberFormat = "@"
    Sheet1.Range("C4").Value2 = nextValue
    Sheet1.Calculate
    FitAmountRow
    Application.EnableEvents = oldEvents
    Exit Sub
Failed:
    number = Err.Number: description = Err.Description
    Application.EnableEvents = oldEvents
    Err.Raise number, "PrepareNumber", description
End Sub

Private Sub RestoreNumber()
    Dim oldEvents As Boolean
    If Not PendingNumber Then Exit Sub
    oldEvents = Application.EnableEvents
    On Error GoTo Done
    Application.EnableEvents = False
    Sheet1.Range("C4").Formula = PreviousFormula
    Me.Saved = PreviousSaved
Done:
    PendingNumber = False
    Application.EnableEvents = oldEvents
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Dim target As Variant, errorText As String, oldEvents As Boolean
    If InternalSave Then Exit Sub
    On Error GoTo Failed
    If SaveAsUI Then
        Cancel = True
        target = Application.GetSaveAsFilename(InitialFileName:=Me.FullName, FileFilter:="Excel Macro-Enabled Workbook (*.xlsm),*.xlsm")
        If VarType(target) = vbBoolean Then Exit Sub
        If LCase$(Right$(CStr(target), 5)) <> ".xlsm" Then
            Notice Module1.ArabicText(405)
            Exit Sub
        End If
        PrepareNumber
        oldEvents = Application.EnableEvents
        InternalSave = True
        On Error GoTo SaveAsFailed
        Application.EnableEvents = False
        Me.SaveAs Filename:=CStr(target), FileFormat:=xlOpenXMLWorkbookMacroEnabled
        PendingNumber = False
        InternalSave = False
        Application.EnableEvents = oldEvents
        Exit Sub
SaveAsFailed:
        errorText = Err.Description
        Application.EnableEvents = oldEvents
        InternalSave = False
        RestoreNumber
        Notice Module1.ArabicText(401) & vbCrLf & errorText
        Exit Sub
    End If
    If Me.ReadOnly Then
        Cancel = True
        Notice Module1.ArabicText(404)
        Exit Sub
    End If
    If PendingNumber Then
        Cancel = True
        Exit Sub
    End If
    PrepareNumber
    Exit Sub
Failed:
    errorText = Err.Description
    Cancel = True
    RestoreNumber
    Notice Module1.ArabicText(401) & vbCrLf & errorText
End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    If InternalSave Or Not PendingNumber Then Exit Sub
    If Success Then
        PendingNumber = False
    Else
        RestoreNumber
        Notice Module1.ArabicText(401)
    End If
End Sub

Private Sub Workbook_SheetCalculate(ByVal Sh As Object)
    If Sh Is Sheet1 Then FitAmountRow
End Sub

Private Sub FitAmountRow()
    Dim width As Double, size As Double, length As Long, lines As Long, height As Double
    If Adjusting Then Exit Sub
    Adjusting = True
    On Error GoTo Done
    If IsError(Sheet1.Range("C23").Value2) Then GoTo Done
    width = Sheet1.Range("C23").MergeArea.Width
    size = Sheet1.Range("C23").Font.Size
    length = Len(CStr(Sheet1.Range("C23").Value2))
    If width > 0 Then
        lines = Int(length * size * 0.6 / width) + 1
        height = (size + 3) * lines + 5
        If height < 26.1 Then height = 26.1
        If height > 90 Then height = 90
        If Abs(Sheet1.Rows(23).RowHeight - height) > 0.1 Then Sheet1.Rows(23).RowHeight = height
    End If
Done:
    Adjusting = False
End Sub


Public Sub SavePostedVoucher()
    Dim oldEvents As Boolean, errorNumber As Long, errorText As String
    If PendingNumber Or InternalSave Then Err.Raise vbObjectError + 730, "SavePostedVoucher", Module1.ArabicText(422)
    If Me.ReadOnly Then Err.Raise vbObjectError + 731, "SavePostedVoucher", Module1.ArabicText(404)
    oldEvents = Application.EnableEvents
    On Error GoTo Failed
    InternalSave = True
    Application.EnableEvents = False
    PrepareNumber
    Sheet2.Calculate
    Me.Save
    If Not Me.Saved Then Err.Raise vbObjectError + 732, "SavePostedVoucher", Module1.ArabicText(422)
    PendingNumber = False
    InternalSave = False
    Application.EnableEvents = oldEvents
    Exit Sub
Failed:
    errorNumber = Err.Number: errorText = Err.Description
    RestoreNumber
    InternalSave = False
    Application.EnableEvents = oldEvents
    Err.Raise errorNumber, "SavePostedVoucher", errorText
End Sub
