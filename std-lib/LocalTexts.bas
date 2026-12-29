Attribute VB_Name = "LocalTexts"
' Texts as the user's locale writes numbers and dates, back into values: what a control with a DataFormat holds (StdDataFormat.Unshown). CDbl and
' CDate read the same in every locale; Format does not write so.
Option Explicit

Private Const LC_POINT As Long = &HE
Private Const LC_THOUSANDS As Long = &HF
Private Const LC_SYMBOL As Long = &H14
Private Const LC_SHORTDATE As Long = &H1F
Private Const LC_AM As Long = &H28
Private Const LC_PM As Long = &H29

' A number: with its groups, the currency's symbol, % and a minus on either side or as (1). False: it is none.
Public Function NumberFrom(ByVal Text As String, ByRef Number As Variant) As Boolean
    Dim s As String, minus As Boolean, percent As Boolean, i As Long, c As String, points As Long, digits As Long, plain As String
    s = Trim$(Text)
    If SysLocale(LC_SYMBOL) <> "" Then s = Trim$(Replace(s, SysLocale(LC_SYMBOL), "", , 1, vbTextCompare))
    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then minus = True: s = Mid$(s, 2, Len(s) - 2)
    If Right$(s, 1) = "%" Then percent = True: s = Left$(s, Len(s) - 1)
    If SysLocale(LC_THOUSANDS) <> "" Then s = Replace(s, SysLocale(LC_THOUSANDS), "")
    If SysLocale(LC_POINT) <> "." Then
        If InStr(s, ".") > 0 Then Exit Function
        s = Replace(s, SysLocale(LC_POINT), ".")
    End If
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case AscW(c) And &HFFFF&
        Case 48 To 57: digits = digits + 1: plain = plain & c
        Case 46: points = points + 1: plain = plain & c
        Case 32, 160, &H202F
        Case 45, &H2212
            If plain <> "" And Right$(plain, 1) Like "[Ee]" Then
                plain = plain & "-"
            ElseIf minus Or (plain <> "" And i < Len(s)) Then
                Exit Function
            Else
                minus = True
            End If
        Case 43: If plain <> "" And Not Right$(plain, 1) Like "[Ee]" Then Exit Function
        Case 69, 101
            If digits = 0 Or InStr(1, plain, "e", vbTextCompare) > 0 Then Exit Function
            plain = plain & "E"
        Case Else: Exit Function
        End Select
    Next
    If digits = 0 Or points > 1 Or Right$(plain, 1) Like "[E-]" Then Exit Function
    On Error GoTo Large
    Number = CDec(plain)
Known:
    If minus Then Number = -Number
    If percent Then Number = Number / 100
    NumberFrom = True
    Exit Function
Large:
    Number = CDbl(plain)
    Resume Known
End Function

' A date, a time or both: numbers in the order of the locale (or the year first), months by name, 24 hours or the locale's AM and PM.
Public Function DateFrom(ByVal Text As String, ByRef Moment As Date) As Boolean
    Dim i As Long, k As Long, c As String, word As String, n(0 To 5) As Long, wide(0 To 5) As Long, count As Long, clock As Long, month1 As Long, half As Long
    Dim y As Long, m As Long, d As Long, order As String, days As Long
    If IsDate(Text) Then Moment = CDate(Text): DateFrom = True: Exit Function
    clock = -1                    ' (where the numbers of the time begin)
    i = 1
    Do While i <= Len(Text)
        c = Mid$(Text, i, 1)
        k = i
        If c Like "#" Then
            Do While Mid$(Text, i, 1) Like "#"
                i = i + 1
            Loop
            If count > 5 Or i - k > 4 Then Exit Function
            n(count) = CLng(Mid$(Text, k, i - k)): wide(count) = i - k
            If clock < 0 And (Mid$(Text, i, 1) = ":" Or count = IIf(month1 > 0, 2, 3)) Then clock = count
            count = count + 1
        ElseIf UCase$(c) <> LCase$(c) Then
            Do While i <= Len(Text) And UCase$(Mid$(Text, i, 1)) <> LCase$(Mid$(Text, i, 1))
                i = i + 1
            Loop
            word = Mid$(Text, k, i - k)
            If IsWord(word, SysLocale(LC_AM)) Or IsWord(word, "AM") Then
                half = 1
            ElseIf IsWord(word, SysLocale(LC_PM)) Or IsWord(word, "PM") Then
                half = 2
            Else
                For m = 1 To 12
                    If IsWord(word, MonthName(m)) Or IsWord(word, MonthName(m, True)) Then Exit For
                Next
                If m <= 12 Then
                    If month1 > 0 Then Exit Function
                    month1 = m
                Else
                    For m = 1 To 7
                        If IsWord(word, WeekdayName(m)) Or IsWord(word, WeekdayName(m, True)) Then Exit For
                    Next
                    If m > 7 Then Exit Function
                End If
            End If
        ElseIf InStr(" .,-/:'" & Chr$(160) & ChrW$(&H202F), c) = 0 Then
            Exit Function
        Else
            i = i + 1
        End If
    Loop
    days = IIf(clock < 0, count, clock)
    If days = 0 Then
        If clock < 0 Or month1 > 0 Then Exit Function
    Else
        y = Year(Now)
        order = OrderOf(SysLocale(LC_SHORTDATE))
        If month1 > 0 Then
            m = month1
            If days > 2 Then Exit Function
            If days = 2 And (wide(0) > 2 Or (Left$(order, 1) = "y" And wide(1) <= 2)) Then
                y = FullYear(n(0), wide(0)): d = n(1)
            Else
                d = n(0)
                If days = 2 Then y = FullYear(n(1), wide(1))
            End If
        ElseIf days = 3 Then
            If wide(0) > 2 Then order = "ymd"
            y = InStr(order, "y") - 1
            y = FullYear(n(y), wide(y)): m = n(InStr(order, "m") - 1): d = n(InStr(order, "d") - 1)
        ElseIf days = 2 Then
            order = Replace(order, "y", "")
            m = n(InStr(order, "m") - 1): d = n(InStr(order, "d") - 1)
        Else
            Exit Function
        End If
        If m < 1 Or m > 12 Or d < 1 Or d > 31 Or y < 100 Then Exit Function
        If Day(DateSerial(y, m, d)) <> d Then Exit Function
        Moment = DateSerial(y, m, d)
    End If
    If clock >= 0 Then
        If count - clock < 2 Or count - clock > 3 Then Exit Function
        If half > 0 Then
            If n(clock) < 1 Or n(clock) > 12 Then Exit Function
            n(clock) = n(clock) Mod 12 + IIf(half = 2, 12, 0)
        End If
        If n(clock) > 23 Or n(clock + 1) > 59 Or n(clock + 2) > 59 Then Exit Function
        If days = 0 Then Moment = 0
        If Moment >= 0 Then Moment = Moment + TimeSerial(n(clock), n(clock + 1), n(clock + 2)) Else Moment = Moment - TimeSerial(n(clock), n(clock + 1), n(clock + 2))
    End If
    DateFrom = True
End Function

' (A short name may have a point at its end.)
Private Function IsWord(ByVal Text As String, ByVal Name As String) As Boolean
    If Right$(Name, 1) = "." Then Name = Left$(Name, Len(Name) - 1)
    If Name <> "" Then IsWord = (StrComp(Text, Name, vbTextCompare) = 0)
End Function

' "dmy", "mdy" or "ymd".
Private Function OrderOf(ByVal Picture As String) As String
    Dim i As Long, c As String
    For i = 1 To Len(Picture)
        c = LCase$(Mid$(Picture, i, 1))
        If InStr("dmy", c) > 0 And InStr(OrderOf, c) = 0 Then OrderOf = OrderOf & c
    Next
    If Len(OrderOf) <> 3 Then OrderOf = "ymd"
End Function

Private Function FullYear(ByVal Given As Long, ByVal Digits As Long) As Long
    FullYear = Given
    If Digits <= 2 Then FullYear = Given + IIf(Given < 50, 2000, 1900)
End Function
