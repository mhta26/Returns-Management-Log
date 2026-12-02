Attribute VB_Name = "Module1"
Option Explicit

Public Function UnicodeText(ByVal encoded As String) As String
    Dim part As Variant
    For Each part In Split(encoded, " ")
        If Len(part) > 0 Then UnicodeText = UnicodeText & ChrW(CLng("&H" & part))
    Next part
End Function

Public Function ArabicText(ByVal id As Long) As String
    Select Case id
    Case 1: ArabicText = UnicodeText("0020 0648")
    Case 2: ArabicText = UnicodeText("0641 0642 0637 0020")
    Case 3: ArabicText = UnicodeText("0020 0644 0627 0020 063A 064A 0631")
    Case 4: ArabicText = UnicodeText("0635 0641 0631")
    Case 5: ArabicText = UnicodeText("0627 0644 0645 0628 0644 063A 0020 063A 064A 0631 0020 0635 0627 0644 062D 0020 0644 0644 062A 0641 0642 064A 0637")
    Case 6: ArabicText = UnicodeText("0627 0644 0645 0628 0644 063A 0020 064A 062A 062C 0627 0648 0632 0020 0627 0644 062D 062F 0020 0627 0644 0645 062F 0639 0648 0645 0020 0644 0644 062A " & _
            "0641 0642 064A 0637")
    Case 10: ArabicText = UnicodeText("")
    Case 11: ArabicText = UnicodeText("0648 0627 062D 062F")
    Case 12: ArabicText = UnicodeText("0627 062B 0646 0627 0646")
    Case 13: ArabicText = UnicodeText("062B 0644 0627 062B 0629")
    Case 14: ArabicText = UnicodeText("0623 0631 0628 0639 0629")
    Case 15: ArabicText = UnicodeText("062E 0645 0633 0629")
    Case 16: ArabicText = UnicodeText("0633 062A 0629")
    Case 17: ArabicText = UnicodeText("0633 0628 0639 0629")
    Case 18: ArabicText = UnicodeText("062B 0645 0627 0646 064A 0629")
    Case 19: ArabicText = UnicodeText("062A 0633 0639 0629")
    Case 30: ArabicText = UnicodeText("")
    Case 31: ArabicText = UnicodeText("0648 0627 062D 062F 0629")
    Case 32: ArabicText = UnicodeText("0627 062B 0646 062A 0627 0646")
    Case 33: ArabicText = UnicodeText("062B 0644 0627 062B")
    Case 34: ArabicText = UnicodeText("0623 0631 0628 0639")
    Case 35: ArabicText = UnicodeText("062E 0645 0633")
    Case 36: ArabicText = UnicodeText("0633 062A")
    Case 37: ArabicText = UnicodeText("0633 0628 0639")
    Case 38: ArabicText = UnicodeText("062B 0645 0627 0646 064A")
    Case 39: ArabicText = UnicodeText("062A 0633 0639")
    Case 50: ArabicText = UnicodeText("0639 0634 0631 0629")
    Case 51: ArabicText = UnicodeText("0623 062D 062F 0020 0639 0634 0631")
    Case 52: ArabicText = UnicodeText("0627 062B 0646 0627 0020 0639 0634 0631")
    Case 53: ArabicText = UnicodeText("062B 0644 0627 062B 0629 0020 0639 0634 0631")
    Case 54: ArabicText = UnicodeText("0623 0631 0628 0639 0629 0020 0639 0634 0631")
    Case 55: ArabicText = UnicodeText("062E 0645 0633 0629 0020 0639 0634 0631")
    Case 56: ArabicText = UnicodeText("0633 062A 0629 0020 0639 0634 0631")
    Case 57: ArabicText = UnicodeText("0633 0628 0639 0629 0020 0639 0634 0631")
    Case 58: ArabicText = UnicodeText("062B 0645 0627 0646 064A 0629 0020 0639 0634 0631")
    Case 59: ArabicText = UnicodeText("062A 0633 0639 0629 0020 0639 0634 0631")
    Case 70: ArabicText = UnicodeText("0639 0634 0631")
    Case 71: ArabicText = UnicodeText("0625 062D 062F 0649 0020 0639 0634 0631 0629")
    Case 72: ArabicText = UnicodeText("0627 062B 0646 062A 0627 0020 0639 0634 0631 0629")
    Case 73: ArabicText = UnicodeText("062B 0644 0627 062B 0020 0639 0634 0631 0629")
    Case 74: ArabicText = UnicodeText("0623 0631 0628 0639 0020 0639 0634 0631 0629")
    Case 75: ArabicText = UnicodeText("062E 0645 0633 0020 0639 0634 0631 0629")
    Case 76: ArabicText = UnicodeText("0633 062A 0020 0639 0634 0631 0629")
    Case 77: ArabicText = UnicodeText("0633 0628 0639 0020 0639 0634 0631 0629")
    Case 78: ArabicText = UnicodeText("062B 0645 0627 0646 064A 0020 0639 0634 0631 0629")
    Case 79: ArabicText = UnicodeText("062A 0633 0639 0020 0639 0634 0631 0629")
    Case 90: ArabicText = UnicodeText("")
    Case 91: ArabicText = UnicodeText("")
    Case 92: ArabicText = UnicodeText("0639 0634 0631 0648 0646")
    Case 93: ArabicText = UnicodeText("062B 0644 0627 062B 0648 0646")
    Case 94: ArabicText = UnicodeText("0623 0631 0628 0639 0648 0646")
    Case 95: ArabicText = UnicodeText("062E 0645 0633 0648 0646")
    Case 96: ArabicText = UnicodeText("0633 062A 0648 0646")
    Case 97: ArabicText = UnicodeText("0633 0628 0639 0648 0646")
    Case 98: ArabicText = UnicodeText("062B 0645 0627 0646 0648 0646")
    Case 99: ArabicText = UnicodeText("062A 0633 0639 0648 0646")
    Case 110: ArabicText = UnicodeText("")
    Case 111: ArabicText = UnicodeText("0645 0627 0626 0629")
    Case 112: ArabicText = UnicodeText("0645 0627 0626 062A 0627 0646")
    Case 113: ArabicText = UnicodeText("062B 0644 0627 062B 0645 0627 0626 0629")
    Case 114: ArabicText = UnicodeText("0623 0631 0628 0639 0645 0627 0626 0629")
    Case 115: ArabicText = UnicodeText("062E 0645 0633 0645 0627 0626 0629")
    Case 116: ArabicText = UnicodeText("0633 062A 0645 0627 0626 0629")
    Case 117: ArabicText = UnicodeText("0633 0628 0639 0645 0627 0626 0629")
    Case 118: ArabicText = UnicodeText("062B 0645 0627 0646 0645 0627 0626 0629")
    Case 119: ArabicText = UnicodeText("062A 0633 0639 0645 0627 0626 0629")
    Case 120: ArabicText = UnicodeText("0645 0627 0626 062A 0627")
    Case 128: ArabicText = UnicodeText("062B 0645 0627 0646 064D")
    Case 141: ArabicText = UnicodeText("0625 062D 062F 0649")
    Case 200: ArabicText = UnicodeText("0631 064A 0627 0644 0020 0633 0639 0648 062F 064A 0020 0648 0627 062D 062F")
    Case 201: ArabicText = UnicodeText("0631 064A 0627 0644 0627 0646 0020 0633 0639 0648 062F 064A 0627 0646")
    Case 202: ArabicText = UnicodeText("0631 064A 0627 0644 0627 062A 0020 0633 0639 0648 062F 064A 0629")
    Case 203: ArabicText = UnicodeText("0631 064A 0627 0644 0020 0633 0639 0648 062F 064A")
    Case 204: ArabicText = UnicodeText("0631 064A 0627 0644 064B 0627 0020 0633 0639 0648 062F 064A 064B 0627")
    Case 210: ArabicText = UnicodeText("0647 0644 0644 0629 0020 0648 0627 062D 062F 0629")
    Case 211: ArabicText = UnicodeText("0647 0644 0644 062A 0627 0646")
    Case 212: ArabicText = UnicodeText("0647 0644 0644 0627 062A")
    Case 213: ArabicText = UnicodeText("0647 0644 0644 0629 064B")
    Case 310: ArabicText = UnicodeText("0623 0644 0641")
    Case 311: ArabicText = UnicodeText("0623 0644 0641 0627 0646")
    Case 312: ArabicText = UnicodeText("0623 0644 0641 0627")
    Case 313: ArabicText = UnicodeText("0622 0644 0627 0641")
    Case 314: ArabicText = UnicodeText("0623 0644 0641 064B 0627")
    Case 320: ArabicText = UnicodeText("0645 0644 064A 0648 0646")
    Case 321: ArabicText = UnicodeText("0645 0644 064A 0648 0646 0627 0646")
    Case 322: ArabicText = UnicodeText("0645 0644 064A 0648 0646 0627")
    Case 323: ArabicText = UnicodeText("0645 0644 0627 064A 064A 0646")
    Case 324: ArabicText = UnicodeText("0645 0644 064A 0648 0646 064B 0627")
    Case 330: ArabicText = UnicodeText("0645 0644 064A 0627 0631")
    Case 331: ArabicText = UnicodeText("0645 0644 064A 0627 0631 0627 0646")
    Case 332: ArabicText = UnicodeText("0645 0644 064A 0627 0631 0627")
    Case 333: ArabicText = UnicodeText("0645 0644 064A 0627 0631 0627 062A")
    Case 334: ArabicText = UnicodeText("0645 0644 064A 0627 0631 064B 0627")
    Case 400: ArabicText = UnicodeText("062A 0631 0642 064A 0645 0020 0625 0630 0646 0020 0627 0644 0635 0631 0641")
    Case 401: ArabicText = UnicodeText("0644 0645 0020 064A 0643 062A 0645 0644 0020 0627 0644 062D 0641 0638 061B 0020 0623 064F 0639 064A 062F 0020 0631 0642 0645 0020 0627 0644 0625 0630 " & _
            "0646 0020 0627 0644 0633 0627 0628 0642 0020 0648 0644 0645 0020 062A 064F 0645 0633 062D 0020 0627 0644 0645 062F 062E 0644 0627 062A 002E")
    Case 402: ArabicText = UnicodeText("0631 0642 0645 0020 0627 0644 0625 0630 0646 0020 063A 064A 0631 0020 0635 0627 0644 062D 002E 0020 064A 062C 0628 0020 0623 0646 0020 064A 0646 062A " & _
            "0647 064A 0020 0628 0623 0631 0642 0627 0645 060C 0020 0645 062B 0644 0020 0043 0050 0056 002D 0032 0030 0032 0036 002D 0030 0030 0031 002E")
    Case 403: ArabicText = UnicodeText("0628 0644 063A 0020 0631 0642 0645 0020 0627 0644 0625 0630 0646 0020 0627 0644 062D 062F 0020 0627 0644 0623 0642 0635 0649 0020 0627 0644 0645 062F " & _
            "0639 0648 0645 002E")
    Case 404: ArabicText = UnicodeText("0627 0644 0645 0644 0641 0020 0644 0644 0642 0631 0627 0621 0629 0020 0641 0642 0637 002E 0020 0627 0633 062A 062E 062F 0645 0020 062D 0641 0638 0020 " & _
            "0628 0627 0633 0645 0020 0644 062D 0641 0638 0020 0646 0633 062E 0629 0020 0642 0627 0628 0644 0629 0020 0644 0644 062A 0639 062F 064A 0644 002E")
    Case 405: ArabicText = UnicodeText("0627 062D 0641 0638 0020 0627 0644 0645 0644 0641 0020 0628 0635 064A 063A 0629 0020 0058 004C 0053 004D 0020 0644 0644 062D 0641 0627 0638 0020 0639 " & _
            "0644 0649 0020 0627 0644 062A 0631 0642 064A 0645 0020 0648 0627 0644 062A 0641 0642 064A 0637 0020 0627 0644 062A 0644 0642 0627 0626 064A 002E")
    Case 410: ArabicText = UnicodeText("0627 0644 0637 0628 0627 0639 0629 0020 0648 062D 0641 0638 0020 0050 0044 0046")
    Case 411: ArabicText = UnicodeText("0627 062D 0641 0638 0020 0627 0644 0645 0635 0646 0641 0020 0623 0648 0644 064B 0627 0020 0641 064A 0020 0645 062C 0644 062F 0020 0645 062D 0644 064A " & _
            "0020 0642 0627 0628 0644 0020 0644 0644 0643 062A 0627 0628 0629 060C 0020 062B 0645 0020 0623 0639 062F 0020 0627 0644 0645 062D 0627 0648 0644 0629 " & _
            "002E")
    Case 412: ArabicText = UnicodeText("062A 0639 0630 0631 0020 0625 0643 0645 0627 0644 0020 0627 0644 0639 0645 0644 064A 0629 002E 0020 0644 0645 0020 062A 064F 0645 0633 062D 0020 0627 " & _
            "0644 0645 062F 062E 0644 0627 062A 002E 0020 0627 0644 062A 0641 0627 0635 064A 0644 003A")
    Case 413: ArabicText = UnicodeText("062A 0645 062A 0020 0627 0644 0637 0628 0627 0639 0629 0020 0648 062D 0641 0638 0020 0050 0044 0046 0020 0648 0627 0644 0645 0635 0646 0641 0020 0628 " & _
            "0627 0644 0631 0642 0645 0020 0627 0644 062A 0627 0644 064A 003A")
    Case 414: ArabicText = UnicodeText("062A 0645 0020 062D 0641 0638 0020 0050 0044 0046 060C 0020 0644 0643 0646 0020 0644 0645 0020 064A 064F 062D 0641 0638 0020 0627 0644 0645 0635 0646 " & _
            "0641 0020 0628 0627 0644 0631 0642 0645 0020 0627 0644 062A 0627 0644 064A 002E 0020 062A 062D 0642 0642 0020 0645 0646 0020 0627 0644 062D 0641 0638 " & _
            "0020 0642 0628 0644 0020 0625 0639 0627 062F 0629 0020 0627 0644 0637 0628 0627 0639 0629 003A")
    Case 415: ArabicText = UnicodeText("0627 0644 0645 0628 0644 063A 0020 063A 064A 0631 0020 0635 0627 0644 062D 0020 0644 0644 0637 0628 0627 0639 0629 002E 0020 0623 062F 062E 0644 0020 " & _
            "0645 0628 0644 063A 064B 0627 0020 0645 0648 062C 0628 064B 0627 0020 0635 062D 064A 062D 064B 0627 002E")
    Case 416: ArabicText = UnicodeText("0623 062F 062E 0644 0020 0627 0633 0645 0020 0627 0644 0633 064A 062F 0020 002F 0020 0627 0644 062C 0647 0629 0020 0641 064A 0020 0627 0644 062E 0644 " & _
            "064A 0629 0020 0043 0035 0020 0642 0628 0644 0020 0627 0644 0637 0628 0627 0639 0629 0020 0648 062D 0641 0638 0020 0050 0044 0046 002E")
    End Select
End Function

Private Function JoinWords(ByVal leftPart As String, ByVal rightPart As String) As String
    If Len(leftPart) = 0 Then
        JoinWords = rightPart
    ElseIf Len(rightPart) = 0 Then
        JoinWords = leftPart
    Else
        JoinWords = leftPart & ArabicText(1) & rightPart
    End If
End Function

Private Function BelowHundred(ByVal n As Long, ByVal feminine As Boolean) As String
    Dim units As Long, tens As Long, firstPart As String
    If n = 0 Then Exit Function
    If n < 10 Then
        If feminine Then BelowHundred = ArabicText(30 + n) Else BelowHundred = ArabicText(10 + n)
    ElseIf n < 20 Then
        If feminine Then BelowHundred = ArabicText(70 + n - 10) Else BelowHundred = ArabicText(50 + n - 10)
    Else
        tens = n \ 10: units = n Mod 10
        If units > 0 Then
            If feminine Then
                If units = 1 Then
                    firstPart = ArabicText(141)
                ElseIf units = 8 Then
                    firstPart = ArabicText(128)
                Else
                    firstPart = ArabicText(30 + units)
                End If
            Else
                firstPart = ArabicText(10 + units)
            End If
        End If
        BelowHundred = JoinWords(firstPart, ArabicText(90 + tens))
    End If
End Function

Private Function BelowThousand(ByVal n As Long, ByVal followingNoun As Boolean) As String
    Dim hundreds As Long, tail As Long, firstPart As String
    hundreds = n \ 100: tail = n Mod 100
    If hundreds > 0 Then
        If hundreds = 2 And tail = 0 And followingNoun Then
            firstPart = ArabicText(120)
        Else
            firstPart = ArabicText(110 + hundreds)
        End If
    End If
    BelowThousand = JoinWords(firstPart, BelowHundred(tail, False))
End Function

Private Function ScaleAmountWords(ByVal groupValue As Long, ByVal scaleIndex As Long, ByVal followingCurrency As Boolean) As String
    Dim textBase As Long, tail As Long, firstPart As String, secondPart As String, scaleLabel As String
    textBase = 300 + scaleIndex * 10
    tail = groupValue Mod 100
    If groupValue = 1 Then
        ScaleAmountWords = ArabicText(textBase)
    ElseIf groupValue = 2 Then
        If followingCurrency Then ScaleAmountWords = ArabicText(textBase + 2) Else ScaleAmountWords = ArabicText(textBase + 1)
    ElseIf groupValue >= 100 And (tail = 1 Or tail = 2) Then
        ' Explicit scaleIndex decomposition keeps 101/102 groups unambiguous and grammatical.
        firstPart = BelowThousand(groupValue - tail, True) & " " & ArabicText(textBase)
        If tail = 1 Then
            secondPart = ArabicText(textBase)
        ElseIf followingCurrency Then
            secondPart = ArabicText(textBase + 2)
        Else
            secondPart = ArabicText(textBase + 1)
        End If
        ScaleAmountWords = JoinWords(firstPart, secondPart)
    Else
        If tail >= 3 And tail <= 10 Then
            scaleLabel = ArabicText(textBase + 3)
        ElseIf tail >= 11 And Not followingCurrency Then
            scaleLabel = ArabicText(textBase + 4)
        Else
            scaleLabel = ArabicText(textBase)
        End If
        ScaleAmountWords = BelowThousand(groupValue, True) & " " & scaleLabel
    End If
End Function

Private Function WholeWords(ByVal number As Currency, ByVal followingCurrency As Boolean) As String
    Dim groups(0 To 3) As Long, i As Long, lowest As Long, part As String
    If number = 0 Then WholeWords = ArabicText(4): Exit Function
    i = 0
    Do While number > 0
        groups(i) = CLng(number - Fix(number / 1000) * 1000)
        number = Fix(number / 1000)
        i = i + 1
    Loop
    lowest = 0
    Do While groups(lowest) = 0
        lowest = lowest + 1
    Loop
    For i = 3 To 0 Step -1
        If groups(i) > 0 Then
            If i = 0 Then
                part = BelowThousand(groups(i), followingCurrency)
            Else
                part = ScaleAmountWords(groups(i), i, followingCurrency And lowest = i)
            End If
            WholeWords = JoinWords(WholeWords, part)
        End If
    Next i
End Function

Private Function Riyals(ByVal n As Currency) As String
    Dim tail As Long, firstPart As String
    If n = 0 Then Riyals = ArabicText(4) & " " & ArabicText(203): Exit Function
    tail = CLng(n - Fix(n / 100) * 100)
    If tail = 1 Or tail = 2 Then
        If n > tail Then firstPart = WholeWords(n - tail, False)
        If tail = 1 Then Riyals = JoinWords(firstPart, ArabicText(200)) Else Riyals = JoinWords(firstPart, ArabicText(201))
    ElseIf tail >= 3 And tail <= 10 Then
        Riyals = WholeWords(n, False) & " " & ArabicText(202)
    ElseIf tail >= 11 Then
        Riyals = WholeWords(n, False) & " " & ArabicText(204)
    Else
        Riyals = WholeWords(n, True) & " " & ArabicText(203)
    End If
End Function

Private Function Halalas(ByVal n As Long) As String
    If n = 0 Then Exit Function
    If n = 1 Then
        Halalas = ArabicText(210)
    ElseIf n = 2 Then
        Halalas = ArabicText(211)
    ElseIf n <= 10 Then
        Halalas = BelowHundred(n, True) & " " & ArabicText(212)
    Else
        Halalas = BelowHundred(n, True) & " " & ArabicText(213)
    End If
End Function

Public Function ArabicMoney(ByVal value As Variant) As Variant
    Dim amount As Variant, cents As Variant, whole As Currency, fraction As Long, words As String
    On Error GoTo InvalidAmount
    If IsError(value) Then ArabicMoney = value: Exit Function
    If IsEmpty(value) Or Len(CStr(value)) = 0 Then ArabicMoney = "": Exit Function
    If VarType(value) = vbBoolean Or Not IsNumeric(value) Then GoTo InvalidAmount
    amount = CDec(value)
    If amount < 0 Then GoTo InvalidAmount
    If amount > 999999999999.99@ Then ArabicMoney = ArabicText(6): Exit Function
    cents = Fix(amount * 100 + 0.5@)
    whole = Fix(cents / 100)
    fraction = CLng(cents - CDec(whole) * 100)
    If whole > 0 Or fraction = 0 Then words = Riyals(whole)
    words = JoinWords(words, Halalas(fraction))
    ArabicMoney = ArabicText(2) & words & ArabicText(3)
    Exit Function
InvalidAmount:
    ArabicMoney = ArabicText(5)
End Function

Public Function LatinDigits(ByVal value As String) As String
    Dim i As Long
    For i = 0 To 9
        value = Replace(value, ChrW(1632 + i), CStr(i))
        value = Replace(value, ChrW(1776 + i), CStr(i))
    Next i
    LatinDigits = value
End Function


Public Sub PrintAndPDF()
    Static busy As Boolean
    Dim tempPath As String, pdfPath As String, stem As String, serial As String
    Dim title As String, message As String, entity As String, i As Long, printed As Boolean, committed As Boolean
    If busy Then Exit Sub
    busy = True
    On Error GoTo Failed
    title = ArabicText(410)
    If Len(ThisWorkbook.Path) = 0 Or InStr(ThisWorkbook.Path, "://") > 0 Or ThisWorkbook.ReadOnly Then
        message = ArabicText(411): GoTo Done
    End If
    Sheet1.Calculate
    If IsError(Sheet1.Range("G22").Value2) Then message = ArabicText(415): GoTo Done
    If Not IsNumeric(Sheet1.Range("G22").Value2) Then message = ArabicText(415): GoTo Done
    If Sheet1.Range("G22").Value2 <= 0 Or Sheet1.Range("G22").Value2 > 999999999999.99@ Then message = ArabicText(415): GoTo Done
    serial = CStr(Sheet1.Range("C4").Value2)
    If IsError(Sheet1.Range("C5").Value2) Then message = ArabicText(416): GoTo Done
    entity = Trim$(CStr(Sheet1.Range("C5").Value2))
    If Len(entity) = 0 Then message = ArabicText(416): GoTo Done
    stem = entity & " - " & serial
    For i = 1 To Len(stem)
        If AscW(Mid$(stem, i, 1)) >= 0 And AscW(Mid$(stem, i, 1)) < 32 Then Mid$(stem, i, 1) = "_"
        If InStr(1, "\/:*?""<>|", Mid$(stem, i, 1), vbBinaryCompare) > 0 Then Mid$(stem, i, 1) = "_"
    Next i
    pdfPath = ThisWorkbook.Path & Application.PathSeparator & stem & ".pdf"
    i = 1
    Do While Len(Dir$(pdfPath)) > 0
        i = i + 1
        pdfPath = ThisWorkbook.Path & Application.PathSeparator & stem & " (" & CStr(i) & ").pdf"
    Loop
    tempPath = ThisWorkbook.Path & Application.PathSeparator & "~voucher_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & Format$(Timer * 100, "00000000") & ".pdf"
    Sheet1.ExportAsFixedFormat Type:=xlTypePDF, Filename:=tempPath, Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    Sheet1.Activate
    ' Excel's print dialog selects the installed printer and copy count, then prints.
    If Not Application.Dialogs(xlDialogPrint).Show Then GoTo Done
    printed = True
    Name tempPath As pdfPath
    tempPath = ""
    committed = True
    ThisWorkbook.Save
    If ThisWorkbook.Saved And CStr(Sheet1.Range("C4").Value2) <> serial Then
        message = ArabicText(413) & vbCrLf & pdfPath
    Else
        message = ArabicText(414) & vbCrLf & pdfPath
    End If
    GoTo Done
Failed:
    message = ArabicText(412) & vbCrLf & Err.Description
    If committed Then message = ArabicText(414) & vbCrLf & pdfPath & vbCrLf & Err.Description
    ' Retain an exported PDF if printing succeeded but renaming failed.
    If printed And Len(tempPath) > 0 Then message = message & vbCrLf & tempPath
Done:
    On Error Resume Next
    If Not printed And Len(tempPath) > 0 Then Kill tempPath
    busy = False
    If Len(message) > 0 Then ThisWorkbook.ShowNotice message, title
    On Error GoTo 0
End Sub
