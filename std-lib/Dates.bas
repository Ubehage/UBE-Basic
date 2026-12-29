Attribute VB_Name = "Dates"
' Dates for the compiler and the library (vb6-lang/12-dates-format.md). A Date is a Double: days since 1899-12-30, the time
' of day as the fraction (before that day too: -1.25 is 1899-12-29 06:00). The Gregorian calendar is carried back to the
' year 1. The compiler's own DateText does the same for constants.
Option Explicit

Private Const HIJRI_FIRST As LongLong = -466580     ' the day number of the first day of the year 1

' The day number of a date of the calendar.
Public Function DayNumber(ByVal Y As LongLong, ByVal M As LongLong, ByVal D As LongLong) As LongLong
    Dim era As LongLong, yoe As LongLong, n As LongLong
    If M <= 2 Then
        Y = Y - 1
        M = M + 9
    Else
        M = M - 3
    End If
    If Y < 0 Then era = (Y - 399) \ 400 Else era = Y \ 400
    yoe = Y - era * 400
    n = (153 * M + 2) \ 5 + D - 1
    n = n + yoe * 365 + yoe \ 4 - yoe \ 100
    DayNumber = era * 146097 + n - 693899
End Function

' The date of day number N.
Public Sub DaySplit(ByVal N As LongLong, ByRef Y As LongLong, ByRef M As LongLong, ByRef D As LongLong)
    Dim era As LongLong, doe As LongLong, yoe As LongLong, doy As LongLong, mp As LongLong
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

Public Function DaysInMonth(ByVal Y As LongLong, ByVal M As LongLong) As LongLong
    Select Case M
    Case 4, 6, 9, 11: DaysInMonth = 30
    Case 2
        DaysInMonth = 28
        If Y Mod 4 = 0 And (Y Mod 100 <> 0 Or Y Mod 400 = 0) Then DaysInMonth = 29
    Case Else: DaysInMonth = 31
    End Select
End Function

' The Date with this day number and time of day.
Public Function DateMake(ByVal Day As LongLong, ByVal Secs As LongLong) As Double
    Dim d As Double
    d = Secs / 86400
    If Day < 0 Then DateMake = Day - d Else DateMake = Day + d
End Function

' The day number of the Date D and its time of day in seconds, to the nearest second (which can be the next day's first).
Public Sub DateSplit(ByVal D As Double, ByRef Day As LongLong, ByRef Secs As LongLong)
    Dim w As Double
    w = Fix(D)
    Day = w
    Secs = Int(Abs(D - w) * 86400 + 0.5)
    If Secs = 86400 Then
        If Day = 2958465 Then
            Secs = 86399
        Else
            Secs = 0
            Day = Day + 1
        End If
    End If
End Sub

Public Function DateInRange(ByVal D As Double) As Boolean
    DateInRange = D > -693594 And D < 2958466
End Function

' N \ D rounded down (D > 0).
Public Function FloorDiv(ByVal N As LongLong, ByVal D As LongLong) As LongLong
    If N < 0 Then FloorDiv = (N - D + 1) \ D Else FloorDiv = N \ D
End Function

' Error 5 for a day number no Date has.
Public Sub NeedDay(ByVal N As LongLong)
    If N < -693593 Or N > 2958465 Then RaiseNumber 5
    If N < HIJRI_FIRST Then
        If CalendarNow() = 1 Then RaiseNumber 5
    End If
End Sub

' ---------------------------------------------------------------- the calendar of the thread
' 0 the Gregorian calendar, 1 the Hijri calendar: the tabular one of Windows and VB6. Months have 30 and 29 days in turn, and
' the last one 30 in 11 of 30 years.

Public Function CalendarNow() As Long
    CalendarNow = MemLong(ThreadBlock + TB_CALENDAR)
End Function

Public Sub CalendarSet(ByVal Calendar As Long)
    If Calendar <> 0 And Calendar <> 1 Then RaiseNumber 5
    MemLong(ThreadBlock + TB_CALENDAR) = Calendar
End Sub

' The days before the Hijri year Y.
Private Function HijriDays(ByVal Y As LongLong) As LongLong
    HijriDays = 354 * (Y - 1) + FloorDiv(4 + 11 * Y, 30)
End Function

' DayNumber, DaySplit and DaysInMonth in the thread's calendar.
Public Function CalNumber(ByVal Y As LongLong, ByVal M As LongLong, ByVal D As LongLong) As LongLong
    If CalendarNow() = 0 Then
        CalNumber = DayNumber(Y, M, D)
    Else
        CalNumber = HIJRI_FIRST + HijriDays(Y) + (59 * (M - 1) + 1) \ 2 + D - 1
    End If
End Function

' (Error 5 before the Hijri calendar's first day.)
Public Sub CalSplit(ByVal N As LongLong, ByRef Y As LongLong, ByRef M As LongLong, ByRef D As LongLong)
    If CalendarNow() = 0 Then DaySplit N, Y, M, D: Exit Sub
    N = N - HIJRI_FIRST
    If N < 0 Then RaiseNumber 5
    Y = N * 30 \ 10631 + 1
    Do While HijriDays(Y) > N
        Y = Y - 1
    Loop
    Do While HijriDays(Y + 1) <= N
        Y = Y + 1
    Loop
    N = N - HijriDays(Y)
    M = 2 * N \ 59 + 1
    If M > 12 Then M = 12
    D = N - (59 * (M - 1) + 1) \ 2 + 1
End Sub

Public Function CalMonthDays(ByVal Y As LongLong, ByVal M As LongLong) As LongLong
    If CalendarNow() = 0 Then
        CalMonthDays = DaysInMonth(Y, M)
    ElseIf M = 12 Then
        CalMonthDays = HijriDays(Y + 1) - HijriDays(Y) - 325
    Else
        CalMonthDays = 29 + M Mod 2
    End If
End Function

' ---------------------------------------------------------------- weeks

' The weekday of day N, 1 to 7, in a week that starts with FirstDay (1 = Sunday).
Public Function WeekdayOf(ByVal N As LongLong, ByVal FirstDay As Long) As Long
    N = (N - FirstDay) Mod 7
    If N < 0 Then N = N + 7
    WeekdayOf = N + 1
End Function

' The day that week 1 of the year Y starts with: the week with 1 January (FirstWeek 1), the first with at least 4 days in the
' year (2), or the first whole one (3).
Private Function WeekOne(ByVal Y As LongLong, ByVal FirstDay As Long, ByVal FirstWeek As Long) As LongLong
    Dim w As Long
    WeekOne = CalNumber(Y, 1, 1)
    w = WeekdayOf(WeekOne, FirstDay)
    WeekOne = WeekOne - (w - 1)
    If (FirstWeek = 2 And w > 4) Or (FirstWeek = 3 And w > 1) Then WeekOne = WeekOne + 7
End Function

' The week of the year that day N is in; days before week 1 are in the last week of the year before. (VB6 counts some of the
' weeks wrong.)
Public Function WeekOfYear(ByVal N As LongLong, ByVal FirstDay As Long, ByVal FirstWeek As Long) As Long
    Dim y As LongLong, m As LongLong, d As LongLong, s As LongLong
    CalSplit N, y, m, d
    If FirstWeek = 2 Then
        If N >= WeekOne(y + 1, FirstDay, 2) Then WeekOfYear = 1: Exit Function
    End If
    s = WeekOne(y, FirstDay, FirstWeek)
    If N < s Then s = WeekOne(y - 1, FirstDay, FirstWeek)
    WeekOfYear = (N - s) \ 7 + 1
End Function

' The first day of the week and the first week of the year that an argument means: 0 is the user's own.
Public Function FirstDayUsed(ByVal FirstDay As Long) As Long
    If FirstDay < 0 Or FirstDay > 7 Then RaiseNumber 5
    If FirstDay = 0 Then FirstDayUsed = SysFirstDay() Else FirstDayUsed = FirstDay
End Function

Public Function FirstWeekUsed(ByVal FirstWeek As Long) As Long
    If FirstWeek < 0 Or FirstWeek > 3 Then RaiseNumber 5
    If FirstWeek = 0 Then FirstWeekUsed = SysFirstWeek() Else FirstWeekUsed = FirstWeek
End Function

' ---------------------------------------------------------------- text to a date

Private Function UnitAt(ByVal S As LongLong, ByVal I As LongLong) As Long
    UnitAt = MemInteger(S + I * 2) And &HFFFF&
End Function

' How many digits stand at I (before N), their value, and I after them.
Private Function Digits(ByVal S As LongLong, ByRef I As LongLong, ByVal N As LongLong, ByRef V As LongLong) As Long
    Dim u As Long
    V = 0
    Do While I < N
        u = UnitAt(S, I)
        If u < 48 Or u > 57 Then Exit Do
        If Digits < 5 Then V = V * 10 + u - 48
        Digits = Digits + 1
        I = I + 1
    Loop
End Function

' A number of one or two digits.
Private Function Short2(ByVal S As LongLong, ByRef I As LongLong, ByVal N As LongLong, ByRef V As LongLong) As Boolean
    Dim k As Long
    k = Digits(S, I, N, V)
    Short2 = (k = 1 Or k = 2)
End Function

' The character U stands at I: I goes past it.
Private Function Passes(ByVal S As LongLong, ByRef I As LongLong, ByVal N As LongLong, ByVal U As Long) As Boolean
    If I >= N Then Exit Function
    If UnitAt(S, I) <> U Then Exit Function
    I = I + 1
    Passes = True
End Function

' The blanks between the parts of a date with a month word, with at most one "-" or "," among them.
Private Function Gap(ByVal S As LongLong, ByRef I As LongLong, ByVal N As LongLong) As Boolean
    Dim u As Long, mark As Boolean
    Do While I < N
        u = UnitAt(S, I)
        If u = 45 Or u = 44 Then
            If mark Then Exit Do
            mark = True
        ElseIf u <> 32 Then
            Exit Do
        End If
        Gap = True
        I = I + 1
    Loop
End Function

' 1 to 12 for the English month at I, its name or its first three letters in any case; 0 for none. The next character is no
' letter.
Private Function MonthAt(ByVal S As LongLong, ByRef I As LongLong, ByVal N As LongLong) As LongLong
    Dim st As LongLong, k As LongLong, j As LongLong, m As LongLong, u As Long, names As LongLong, w As Long
    st = I
    Do While I < N
        u = UnitAt(S, I) Or 32
        If u < 97 Or u > 122 Then Exit Do
        I = I + 1
    Loop
    k = I - st
    If k < 3 Or k > 9 Then Exit Function
    names = StrPtr("january   february  march     april     may       june      july      august    september october   november  december  ")
    For m = 0 To 11
        For j = 0 To 9
            If j < 9 Then w = UnitAt(names, m * 10 + j) Else w = 32
            If j = k Then
                If k = 3 Or w = 32 Then MonthAt = m + 1: Exit Function
                Exit For
            End If
            If (UnitAt(S, st + j) Or 32) <> w Then Exit For
        Next
    Next
End Function

' The time whose hour H ends at I, to the end of the text.
Private Function TimeRest(ByVal S As LongLong, ByVal I As LongLong, ByVal N As LongLong, ByVal H As LongLong, ByRef Secs As LongLong) As Boolean
    Dim mi As LongLong, sec As LongLong
    If Not Passes(S, I, N, 58) Then Exit Function
    If Not Short2(S, I, N, mi) Then Exit Function
    If I < N Then
        If Not Passes(S, I, N, 58) Then Exit Function
        If Not Short2(S, I, N, sec) Then Exit Function
        If I < N Then Exit Function
    End If
    If H > 23 Or mi > 59 Or sec > 59 Then Exit Function
    Secs = (H * 60 + mi) * 60 + sec
    TimeRest = True
End Function

' Reads the text S as a date, a time or both: "2026-12-11 14:30:05", either part alone, or the date as "26 Dec 2026" or
' "December 26, 2026". False: it is none. The first form has the date of the thread's calendar.
Public Function DateRead(ByVal S As LongLong, ByRef Day As LongLong, ByRef Secs As LongLong) As Boolean
    Dim i As LongLong, n As LongLong, a As LongLong, y As LongLong, m As LongLong, d As LongLong, k As Long, words As Boolean
    Day = 0
    Secs = 0
    n = StrLenB(S) \ 2
    ' (text ends at its first Chr(0), as for numbers)
    For i = 0 To n - 1
        If MemInteger(S + i * 2) = 0 Then n = i: Exit For
    Next
    i = 0
    Do While i < n
        If Not IsNumBlank(UnitAt(S, i)) Then Exit Do
        i = i + 1
    Loop
    Do While n > i
        If Not IsNumBlank(UnitAt(S, n - 1)) Then Exit Do
        n = n - 1
    Loop
    If i >= n Then Exit Function
    k = Digits(S, i, n, a)
    If k = 1 Or k = 2 Then
        If i < n Then
            If UnitAt(S, i) = 58 Then DateRead = TimeRest(S, i, n, a, Secs): Exit Function
        End If
        d = a
        words = True
        If Not Gap(S, i, n) Then Exit Function
        m = MonthAt(S, i, n)
        If m = 0 Then Exit Function
        If Not Gap(S, i, n) Then Exit Function
        If Digits(S, i, n, y) <> 4 Then Exit Function
    ElseIf k = 4 Then
        y = a
        If Not Passes(S, i, n, 45) Then Exit Function
        If Not Short2(S, i, n, m) Then Exit Function
        If Not Passes(S, i, n, 45) Then Exit Function
        If Not Short2(S, i, n, d) Then Exit Function
    ElseIf k = 0 Then
        words = True
        m = MonthAt(S, i, n)
        If m = 0 Then Exit Function
        If Not Gap(S, i, n) Then Exit Function
        If Not Short2(S, i, n, d) Then Exit Function
        If Not Gap(S, i, n) Then Exit Function
        If Digits(S, i, n, y) <> 4 Then Exit Function
    Else
        Exit Function
    End If
    If y < 1 Or m < 1 Or m > 12 Or d < 1 Then Exit Function
    If words Then k = DaysInMonth(y, m) Else k = CalMonthDays(y, m)
    If d > k Then Exit Function
    If i < n Then
        If Not Passes(S, i, n, 32) Then Exit Function
        If Not Short2(S, i, n, a) Then Exit Function
        If Not TimeRest(S, i, n, a, Secs) Then Exit Function
    End If
    If words Then a = DayNumber(y, m, d) Else a = CalNumber(y, m, d)
    If a > 2958465 Then Exit Function
    Day = a
    DateRead = True
End Function

' Text as a Date: a date or a time, else a number in the range of the Dates. Error 13 for any other.
Public Function StrToDate(ByVal S As LongLong) As Double
    Dim day As LongLong, secs As LongLong, d As Double
    If DateRead(S, day, secs) Then StrToDate = DateMake(day, secs): Exit Function
    On Error GoTo NotOne
    MemLongLong(VarPtr(d)) = StrToDouble(S, False)
    On Error GoTo 0
    If Not DateInRange(d) Then RaiseNumber 13
    StrToDate = d
    Exit Function
NotOne:
    ' (a number too large for a Double too)
    RaiseNumber 13
End Function

' ---------------------------------------------------------------- a date as text

' Writes N with Width digits at P; gives the place after them.
Private Function PutDigits(ByVal P As LongLong, ByVal N As LongLong, ByVal Width As Long) As LongLong
    Dim i As Long
    For i = Width - 1 To 0 Step -1
        MemInteger(P + i * 2) = 48 + N Mod 10
        N = N \ 10
    Next
    PutDigits = P + Width * 2
End Function

' A new String with the Date D: "2026-12-11 14:30:05", without the date on 1899-12-30, without the time at midnight of
' another day. The date is the one of the thread's calendar.
Public Function StrFromDate(ByVal D As Double) As LongLong
    Dim day As LongLong, secs As LongLong, y As LongLong, m As LongLong, dd As LongLong, r As LongLong, p As LongLong
    DateSplit D, day, secs
    If day = 0 Then
        r = StrAlloc(16)
        p = r
    Else
        CalSplit day, y, m, dd
        If secs = 0 Then r = StrAlloc(20) Else r = StrAlloc(38)
        p = PutDigits(r, y, 4)
        MemInteger(p) = 45
        p = PutDigits(p + 2, m, 2)
        MemInteger(p) = 45
        p = PutDigits(p + 2, dd, 2)
        StrFromDate = r
        If secs = 0 Then Exit Function
        MemInteger(p) = 32
        p = p + 2
    End If
    p = PutDigits(p, secs \ 3600, 2)
    MemInteger(p) = 58
    p = PutDigits(p + 2, (secs \ 60) Mod 60, 2)
    MemInteger(p) = 58
    p = PutDigits(p + 2, secs Mod 60, 2)
    StrFromDate = r
End Function
