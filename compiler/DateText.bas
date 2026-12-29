Attribute VB_Name = "DateText"
' Dates the compiler works out itself: date literals and constants. A Date is its Double's bits (SoftFloat): days since
' 1899-12-30, the time of day as the fraction (before that day too: -1.25 is 1899-12-29 06:00). The Gregorian calendar
' is carried back to the year 1. At run time std-lib's Dates does the same.
Option Explicit

Private Const MONTHS As String = "january   february  march     april     may       june      july      august    september october   november  december  "

' The parts of a date literal: numbers, words and the characters between them.
Private Type Tokens
    Count As Long
    At As Long
    Kind(0 To 15) As Long       ' 1 a number, 2 a word, 3 another character, 0 the end
    Text(0 To 15) As String
End Type

' The day number of a date of the calendar.
Public Function DayNumber(ByVal Y As Long, ByVal M As Long, ByVal D As Long) As Long
    Dim era As Long, yoe As Long, mp As Long, n As Long
    If M <= 2 Then Y = Y - 1: mp = M + 9 Else mp = M - 3
    era = Y \ 400
    yoe = Y - era * 400
    n = (153 * mp + 2) \ 5 + D - 1
    n = yoe * 365 + yoe \ 4 - yoe \ 100 + n
    DayNumber = era * 146097 + n - 693899
End Function

Private Sub DaySplit(ByVal N As Long, ByRef Y As Long, ByRef M As Long, ByRef D As Long)
    Dim era As Long, doe As Long, yoe As Long, doy As Long, mp As Long
    N = N + 693899
    era = N \ 146097
    doe = N - era * 146097
    yoe = (doe - doe \ 1460 + doe \ 36524 - doe \ 146096) \ 365
    doy = doe - (365 * yoe + yoe \ 4 - yoe \ 100)
    mp = (5 * doy + 2) \ 153
    D = doy - (153 * mp + 2) \ 5 + 1
    If mp < 10 Then M = mp + 3 Else M = mp - 9
    Y = yoe + era * 400
    If M <= 2 Then Y = Y + 1
End Sub

Private Function DaysInMonth(ByVal Y As Long, ByVal M As Long) As Long
    Select Case M
    Case 4, 6, 9, 11: DaysInMonth = 30
    Case 2
        DaysInMonth = 28
        If Y Mod 4 = 0 And (Y Mod 100 <> 0 Or Y Mod 400 = 0) Then DaysInMonth = 29
    Case Else: DaysInMonth = 31
    End Select
End Function

Private Function IsDay(ByVal Y As Long, ByVal M As Long, ByVal D As Long) As Boolean
    If Y < 1 Or Y > 9999 Or M < 1 Or M > 12 Or D < 1 Then Exit Function
    IsDay = (D <= DaysInMonth(Y, M))
End Function

' 1 to 12 for an English month: its name, its first three letters or (Loose) any beginning of three letters or more.
Private Function MonthOf(ByVal Word As String, ByVal Loose As Boolean) As Long
    Dim i As Long, nm As String
    Word = LCase$(Word)
    If Len(Word) < 3 Then Exit Function
    For i = 1 To 12
        nm = RTrim$(Mid$(MONTHS, i * 10 - 9, 10))
        If nm = Word Or Left$(nm, 3) = Word Or (Loose And Left$(nm, Len(Word)) = Word) Then MonthOf = i: Exit Function
    Next
End Function

' The bits of the Date with this day number and time of day.
Private Function DateBits(ByVal dayNo As Long, ByVal Secs As Long) As String
    Dim a As String, b As String, r As Long
    r = SfFromWhole(CStr(dayNo), False, a)
    If Secs > 0 Then
        r = SfFromWhole(CStr(Secs), False, b)
        r = SfArith(b, "/", WholeBits("86400"), False, b)
        If dayNo < 0 Then r = SfArith(a, "-", b, False, a) Else r = SfArith(a, "+", b, False, a)
    End If
    DateBits = a
End Function

Private Function WholeBits(ByVal Value As String) As String
    Dim r As Long, b As String
    r = SfFromWhole(Value, False, b)
    WholeBits = b
End Function

' Whether the Double Bits is a Date: 0001-01-01 to 9999-12-31.
Public Function DateFits(ByVal Bits As String) As Boolean
    DateFits = SfCompare(Bits, WholeBits("-693594")) > 0 And SfCompare(Bits, WholeBits("2958466")) < 0
End Function

' ---------------------------------------------------------------- literals

' Text, what stands between two "#", as a Date. 0: it does not look like a date (nothing is said of it); 1: Bits is the
' Date; 2: it is wrong, Message says how. Month/day/year (the other way round when the first is above 12), year-month-day,
' or with an English month; a time with or without AM or PM (vb6-lang/01-language.md "Date literals").
Public Function DateLiteral(ByVal Text As String, ByRef Bits As String, ByRef Message As String) As Long
    Dim t As Tokens, k(1 To 3) As Long, s(1 To 3) As String, i As Long, y As Long, m As Long, d As Long, w As Long
    Dim ys As String, dayNo As Long, secs As Long, comma As Boolean
    If Not Split3(Text, t) Then Exit Function
    If t.Kind(0) = 1 And IsTimeAt(t, 0) Then
        i = ReadTime(t, secs)
        If i <> 1 Then DateLiteral = i: Message = "the time #" & Text & "# does not exist": Exit Function
        Bits = DateBits(0, secs)
        DateLiteral = 1
        Exit Function
    End If
    For i = 1 To 3
        k(i) = t.Kind(t.At)
        s(i) = t.Text(t.At)
        If i = 3 And (k(3) = 0 Or IsTimeAt(t, t.At)) Then
            If comma And w = 0 Then Exit Function
            DateLiteral = 2: Message = "the date #" & Text & "# needs a year": Exit Function
        End If
        If k(i) = 2 Then
            If w <> 0 Or i = 3 Then Exit Function
            w = i
            m = MonthOf(s(i), True)
            If m = 0 Then Exit Function
        ElseIf k(i) <> 1 Or Len(s(i)) > 4 Then
            Exit Function
        End If
        t.At = t.At + 1
        If i < 3 And t.Kind(t.At) = 3 Then
            If InStr("/-,", t.Text(t.At)) = 0 Then Exit Function
            If t.Text(t.At) = "," Then comma = True
            t.At = t.At + 1
        End If
    Next
    ' (1, 2, 3 is no date: the numbers after a file's)
    If comma And w = 0 Then Exit Function
    If w = 1 Then
        d = CLng(s(2)): ys = s(3)
    ElseIf w = 2 Then
        If Len(s(1)) > 2 Then ys = s(1): d = CLng(s(3)) Else d = CLng(s(1)): ys = s(3)
    ElseIf Len(s(1)) > 2 Then
        ys = s(1): m = CLng(s(2)): d = CLng(s(3))
    Else
        m = CLng(s(1)): d = CLng(s(2)): ys = s(3)
        If m > 12 And d <= 12 Then i = m: m = d: d = i
    End If
    y = CLng(ys)
    If Len(ys) <= 2 Then
        ' the fixed window 1950 to 2049
        If y < 50 Then y = y + 2000 Else y = y + 1900
    End If
    DateLiteral = 2
    Message = "the date #" & Text & "# does not exist"
    If t.Kind(t.At) <> 0 Then
        If t.Kind(t.At) <> 1 Or Not IsTimeAt(t, t.At) Then DateLiteral = 0: Exit Function
        i = ReadTime(t, secs)
        If i <> 1 Then DateLiteral = i: Exit Function
    End If
    If Not IsDay(y, m, d) Then Exit Function
    dayNo = DayNumber(y, m, d)
    Bits = DateBits(dayNo, secs)
    DateLiteral = 1
End Function

' The numbers, words and other characters of Text. False: something that is in no date.
Private Function Split3(ByVal Text As String, ByRef T As Tokens) As Boolean
    Dim i As Long, k As Long, c As String, last As Long
    For i = 1 To Len(Text)
        c = LCase$(Mid$(Text, i, 1))
        If c = " " Then
            k = 0
        ElseIf c >= "0" And c <= "9" Then
            k = 1
        ElseIf c >= "a" And c <= "z" Then
            k = 2
        ElseIf InStr("/-,:", c) > 0 Then
            k = 3
        Else
            Exit Function
        End If
        If k <> 0 Then
            If k <> last Or k = 3 Then
                If T.Count = 15 Then Exit Function
                T.Kind(T.Count) = k
                T.Count = T.Count + 1
            End If
            T.Text(T.Count - 1) = T.Text(T.Count - 1) & c
        End If
        last = k
    Next
    Split3 = (T.Count > 0)
End Function

' Whether the number at token I is an hour: ":" or AM or PM follows.
Private Function IsTimeAt(ByRef T As Tokens, ByVal I As Long) As Boolean
    If T.Kind(I) <> 1 Then Exit Function
    IsTimeAt = (T.Text(I + 1) = ":" Or HalfOf(T.Text(I + 1)) > 0)
End Function

' 1 for AM, 2 for PM.
Private Function HalfOf(ByVal Word As String) As Long
    If Word = "am" Or Word = "a" Then HalfOf = 1
    If Word = "pm" Or Word = "p" Then HalfOf = 2
End Function

' The time from the token T.At to the end. 1: read; 2: there is no such time; 0: it is no time.
Private Function ReadTime(ByRef T As Tokens, ByRef Secs As Long) As Long
    Dim v(0 To 2) As Long, n As Long, half As Long
    Do
        If T.Kind(T.At) <> 1 Then Exit Function
        If Len(T.Text(T.At)) > 2 Then ReadTime = 2: Exit Function
        v(n) = CLng(T.Text(T.At))
        n = n + 1
        T.At = T.At + 1
        If T.Text(T.At) <> ":" Or n = 3 Then Exit Do
        T.At = T.At + 1
    Loop
    half = HalfOf(T.Text(T.At))
    If half > 0 Then T.At = T.At + 1
    If T.Kind(T.At) <> 0 Then Exit Function
    ReadTime = 2
    If half > 0 Then
        If v(0) < 1 Or v(0) > 12 Then Exit Function
        If v(0) = 12 Then v(0) = 0
        If half = 2 Then v(0) = v(0) + 12
    End If
    If v(0) > 23 Or v(1) > 59 Or v(2) > 59 Then Exit Function
    Secs = (v(0) * 60& + v(1)) * 60& + v(2)
    ReadTime = 1
End Function

' ---------------------------------------------------------------- text, as at run time (std-lib's Dates.DateRead)

' Text to a Date. False: it is none. "2026-12-11 14:30:05", either part alone, "26 Dec 2026" or "December 26, 2026".
Public Function DateFromText(ByVal Text As String, ByRef Bits As String) As Boolean
    Dim i As Long, a As Long, b As Long, c As Long, la As Long, y As Long, d As Long, secs As Long
    i = InStr(Text, Chr$(0))
    If i > 0 Then Text = Left$(Text, i - 1)
    Text = TrimBlanks(Text)
    i = 1
    la = Digits(Text, i, a)
    If la > 0 Then
        If la <= 2 And Mid$(Text, i, 1) = ":" Then
            If Not TimeRest(Text, i, a, secs) Then Exit Function
            Bits = DateBits(0, secs)
            DateFromText = True
            Exit Function
        End If
        If la = 4 Then
            If Mid$(Text, i, 1) <> "-" Then Exit Function
            i = i + 1
            If Not Short2(Text, i, b) Then Exit Function
            If Mid$(Text, i, 1) <> "-" Then Exit Function
            i = i + 1
            If Not Short2(Text, i, d) Then Exit Function
            y = a
        ElseIf la <= 2 Then
            d = a
            If Not Gap(Text, i) Then Exit Function
            b = MonthAt(Text, i)
            If b = 0 Then Exit Function
            If Not Gap(Text, i) Then Exit Function
            If Digits(Text, i, y) <> 4 Then Exit Function
        Else
            Exit Function
        End If
    Else
        b = MonthAt(Text, i)
        If b = 0 Then Exit Function
        If Not Gap(Text, i) Then Exit Function
        If Not Short2(Text, i, d) Then Exit Function
        If Not Gap(Text, i) Then Exit Function
        If Digits(Text, i, y) <> 4 Then Exit Function
    End If
    If Not IsDay(y, b, d) Then Exit Function
    If i <= Len(Text) Then
        If Mid$(Text, i, 1) <> " " Then Exit Function
        i = i + 1
        If Not Short2(Text, i, c) Then Exit Function
        If Not TimeRest(Text, i, c, secs) Then Exit Function
    End If
    Bits = DateBits(DayNumber(y, b, d), secs)
    DateFromText = True
End Function

' How many digits stand at I, their value and I after them.
Private Function Digits(ByVal Text As String, ByRef I As Long, ByRef V As Long) As Long
    Dim c As String
    V = 0
    Do While I <= Len(Text)
        c = Mid$(Text, I, 1)
        If c < "0" Or c > "9" Then Exit Do
        If Digits < 5 Then V = V * 10 + AscW(c) - 48
        Digits = Digits + 1
        I = I + 1
    Loop
End Function

Private Function Short2(ByVal Text As String, ByRef I As Long, ByRef V As Long) As Boolean
    Dim n As Long
    n = Digits(Text, I, V)
    Short2 = (n = 1 Or n = 2)
End Function

' The blanks between the parts of a date with a month word, with at most one "-" or "," among them.
Private Function Gap(ByVal Text As String, ByRef I As Long) As Boolean
    Dim c As String, mark As Boolean
    Do
        c = Mid$(Text, I, 1)
        If c = " " Then
        ElseIf (c = "-" Or c = ",") And Not mark Then
            mark = True
        Else
            Exit Do
        End If
        Gap = True
        I = I + 1
    Loop
End Function

Private Function MonthAt(ByVal Text As String, ByRef I As Long) As Long
    Dim s As Long, c As String
    s = I
    Do While I <= Len(Text)
        c = LCase$(Mid$(Text, I, 1))
        If c < "a" Or c > "z" Then Exit Do
        I = I + 1
    Loop
    MonthAt = MonthOf(Mid$(Text, s, I - s), False)
End Function

' The time whose hour H ends at I, to the end of the text.
Private Function TimeRest(ByVal Text As String, ByVal I As Long, ByVal H As Long, ByRef Secs As Long) As Boolean
    Dim mi As Long, s As Long
    If Mid$(Text, I, 1) <> ":" Then Exit Function
    I = I + 1
    If Not Short2(Text, I, mi) Then Exit Function
    If I <= Len(Text) Then
        If Mid$(Text, I, 1) <> ":" Then Exit Function
        I = I + 1
        If Not Short2(Text, I, s) Then Exit Function
        If I <= Len(Text) Then Exit Function
    End If
    If H > 23 Or mi > 59 Or s > 59 Then Exit Function
    Secs = (H * 60 + mi) * 60 + s
    TimeRest = True
End Function

' A Date as text, to the nearest second: "2026-12-11 14:30:05", without the date on 1899-12-30, without the time at
' midnight of another day.
Public Function DateToText(ByVal Bits As String) As String
    Dim neg As Boolean, a As String, dayNo As Long, w As String, secs As Long, y As Long, m As Long, d As Long, r As Long
    neg = SfCompare(Bits, WholeBits("0")) < 0
    a = Bits
    If neg Then a = SfNegate(a)
    w = FloorOf(a)
    dayNo = CLng(w)
    r = SfArith(a, "-", WholeBits(w), False, a)
    r = SfArith(a, "*", WholeBits("86400"), False, a)
    r = SfArith(a, "+", "3FE0000000000000", False, a)
    secs = CLng(FloorOf(a))
    If neg Then dayNo = -dayNo
    If secs = 86400 Then
        If dayNo = 2958465 Then secs = 86399 Else secs = 0: dayNo = dayNo + 1
    End If
    If dayNo <> 0 Then
        DaySplit dayNo, y, m, d
        DateToText = Pad(y, 4) & "-" & Pad(m, 2) & "-" & Pad(d, 2)
        If secs = 0 Then Exit Function
        DateToText = DateToText & " "
    End If
    DateToText = DateToText & Pad(secs \ 3600, 2) & ":" & Pad((secs \ 60) Mod 60, 2) & ":" & Pad(secs Mod 60, 2)
End Function

Private Function Pad(ByVal N As Long, ByVal Width As Long) As String
    Pad = Right$("000" & CStr(N), Width)
End Function

' The whole number at or below a Double that is not negative.
Private Function FloorOf(ByVal Bits As String) As String
    FloorOf = SfToWhole(Bits)
    If SfCompare(WholeBits(FloorOf), Bits) > 0 Then FloorOf = CStr(CLng(FloorOf) - 1)
End Function
