Attribute VB_Name = "SearchWindow"
Attribute VB_Base = "0{5608AA6A-9128-4FC6-8A39-C9F0D96C97B3}{14348606-2A28-49ED-9980-4D5F86052665}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
Private WithEvents Results As MSForms.ListBox
Attribute Results.VB_VarHelpID = -1
Private WithEvents AcceptButton As MSForms.CommandButton
Attribute AcceptButton.VB_VarHelpID = -1
Private WithEvents CancelButton As MSForms.CommandButton
Attribute CancelButton.VB_VarHelpID = -1
Private Details As MSForms.label
Private DataRows As Variant, Keys() As String, Matched() As Long
Private Ready As Boolean
Public ChosenRow As Long
Public ChosenCode As String, ChosenName As String

Private Sub UserForm_Initialize()
    Dim control As Object, label As MSForms.label, i As Long, x As Single
    Dim widths As Variant, headings As Variant
    Ready = False
    Me.Caption = Module1.Caption(1)
    Me.Width = 805: Me.Height = 480
    If Application.Width > 650 And Me.Width > Application.Width - 30 Then Me.Width = Application.Width - 30
    Me.StartUpPosition = 1
    Me.BackColor = RGB(243, 246, 250)
    Me.Font.Name = "Arial": Me.Font.Size = 10
    For Each control In Me.Controls
        control.Visible = False
    Next control
    Set label = Me.Controls.Add("Forms.Label.1", "SearchHeading", True)
    With label
        .Left = 15: .Top = 12: .Width = Me.InsideWidth - 30: .Height = 23
        .Caption = Module1.Caption(2): .TextAlign = 3
        .ForeColor = RGB(30, 58, 95): .BackStyle = 0
    End With
    With Me.TextBox1
        .Visible = True: .Left = 15: .Top = 39: .Width = Me.InsideWidth - 30: .Height = 29
        .TextAlign = 3: .Font.Name = "Arial": .Font.Size = 12
        .TabIndex = 0: .value = ""
    End With
    Set Results = Me.Controls.Add("Forms.ListBox.1", "ProductResults", True)
    widths = Array(60, 60, 60, 58, 58, 58, 100, Me.InsideWidth - 484)
    headings = Array(14, 13, 12, 11, 10, 9, 8, 7)
    x = 15
    For i = 0 To 7
        Set label = Me.Controls.Add("Forms.Label.1", "ColumnHeading" & i, True)
        With label
            .Left = x: .Top = 78: .Width = widths(i): .Height = 28
            .Caption = Module1.Caption(headings(i)): .TextAlign = 2
            .BackColor = RGB(30, 58, 95): .ForeColor = RGB(255, 255, 255)
            .Font.Size = 8: .Font.Bold = True
        End With
        x = x + widths(i)
    Next i
    With Results
        .Left = 15: .Top = 108: .Width = Me.InsideWidth - 30: .Height = 215
        .ColumnCount = 8
        .ColumnWidths = "60 pt;60 pt;60 pt;58 pt;58 pt;58 pt;100 pt;" & CStr(Me.InsideWidth - 484) & " pt"
        .Font.Name = "Arial": .Font.Size = 10
        .TextAlign = 3: .MultiSelect = 0: .TabIndex = 1
    End With
    With Me.Label1
        .Visible = True: .Left = 15: .Top = 328: .Width = Me.InsideWidth - 30: .Height = 20
        .TextAlign = 3: .BackStyle = 0: .ForeColor = RGB(30, 58, 95)
    End With
    Set Details = Me.Controls.Add("Forms.Label.1", "ProductDetails", True)
    With Details
        .Left = 15: .Top = 352: .Width = Me.InsideWidth - 30: .Height = 51
        .TextAlign = 3: .BackColor = RGB(232, 240, 248): .Font.Size = 9
        .WordWrap = True
    End With
    With Me.Label2
        .Visible = True: .Left = 235: .Top = 414: .Width = Me.InsideWidth - 250: .Height = 28
        .TextAlign = 3: .BackStyle = 0: .Caption = Module1.Caption(23): .Font.Size = 8
    End With
    Set AcceptButton = Me.Controls.Add("Forms.CommandButton.1", "ProductAccept", True)
    With AcceptButton
        .Left = 15: .Top = 413: .Width = 116: .Height = 30
        .Caption = Module1.Caption(3): .Default = True
        .BackColor = RGB(30, 58, 95): .ForeColor = RGB(255, 255, 255)
        .Font.Bold = True: .TabIndex = 2
    End With
    Set CancelButton = Me.Controls.Add("Forms.CommandButton.1", "ProductCancel", True)
    With CancelButton
        .Left = 140: .Top = 413: .Width = 80: .Height = 30
        .Caption = Module1.Caption(4): .Cancel = True: .TabIndex = 3
    End With
End Sub

Public Sub Configure(ByVal destination As Long)
    Dim i As Long, last As Long
    Ready = False
    ChosenRow = 0: ChosenCode = "": ChosenName = ""
    Me.Caption = Module1.Caption(1) & " - " & Module1.Caption(21) & CStr(destination)
    last = Module1.EntryRange("PC_Codes").Rows.Count
    If last >= 1 Then
        DataRows = Module1.CatalogData()
        ReDim Keys(1 To UBound(DataRows, 1))
        For i = 1 To UBound(DataRows, 1)
            Keys(i) = Module1.Normalize(Module1.Display(DataRows(i, 1)) & " " & Module1.Display(DataRows(i, 2)))
        Next i
    End If
    Ready = True
    FilterResults
End Sub

Private Sub UserForm_Activate()
    Me.TextBox1.SetFocus
End Sub

Private Sub TextBox1_Change()
    If Ready Then FilterResults
End Sub

Private Sub FilterResults()
    Dim i As Long, j As Long, count As Long, token As Variant, tokens As Variant
    Dim accepted As Boolean, output() As Variant, sourceColumns As Variant, col As Long
    Results.Clear: AcceptButton.Enabled = False: Details.Caption = ""
    If Not IsArray(DataRows) Then Me.Label1.Caption = Module1.Caption(6): Exit Sub
    tokens = Split(Module1.Normalize(Me.TextBox1.value), " ")
    ReDim Matched(1 To UBound(DataRows, 1))
    For i = 1 To UBound(DataRows, 1)
        accepted = Len(Module1.Display(DataRows(i, 1))) > 0 And Len(Module1.Display(DataRows(i, 2))) > 0
        For Each token In tokens
            If Len(token) > 0 Then
                If InStr(1, Keys(i), CStr(token), vbBinaryCompare) = 0 Then accepted = False: Exit For
            End If
        Next token
        If accepted Then count = count + 1: Matched(count) = i
    Next i
    If count > 0 Then
        ReDim output(0 To count - 1, 0 To 7)
        sourceColumns = Array(8, 7, 5, 6, 4, 3, 1, 2)
        For j = 1 To count
            i = Matched(j)
            For col = 0 To 7
                output(j - 1, col) = Module1.Display(DataRows(i, sourceColumns(col)), col <= 2)
            Next col
        Next j
        Results.List = output: Results.ListIndex = 0: AcceptButton.Enabled = True
        ShowDetails
        Me.Label1.Caption = Module1.Caption(5) & CStr(count)
    Else
        Me.Label1.Caption = Module1.Caption(6)
    End If
End Sub

Private Sub ShowDetails()
    Dim i As Long
    If Results.ListIndex < 0 Then Exit Sub
    i = Matched(Results.ListIndex + 1)
    Details.Caption = Module1.Display(DataRows(i, 2)) & vbCrLf & _
        Module1.Caption(8) & ": " & Module1.Display(DataRows(i, 1)) & " | " & _
        Module1.Caption(9) & ": " & Module1.Display(DataRows(i, 3)) & " | " & _
        Module1.Caption(10) & ": " & Module1.Display(DataRows(i, 4)) & " | " & _
        Module1.Caption(11) & ": " & Module1.Display(DataRows(i, 6))
End Sub

Private Sub Results_Change()
    If Ready Then ShowDetails
End Sub

Private Sub AcceptButton_Click()
    If Results.ListIndex < 0 Then Exit Sub
    ChosenRow = Matched(Results.ListIndex + 1) + Module1.EntryRange("PC_Codes").Row - 1
    ChosenCode = Module1.Display(DataRows(Matched(Results.ListIndex + 1), 1))
    ChosenName = Module1.Display(DataRows(Matched(Results.ListIndex + 1), 2))
    Me.Hide
End Sub

Private Sub Results_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    AcceptButton_Click
End Sub

Private Sub Results_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then KeyCode = 0: AcceptButton_Click
End Sub

Private Sub TextBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 40 And Results.ListCount > 0 Then Results.SetFocus: KeyCode = 0
End Sub

Private Sub CancelButton_Click()
    ChosenRow = 0: Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then Cancel = True: ChosenRow = 0: Me.Hide
End Sub
