Attribute VB_Name = "Clock"
' The clock for std-lib and the compiler (vb6-lang/12-dates-format.md "Clock and current time"): local time, Date$, Time$,
' Timer, and setting the system's clock.
Option Explicit

' The day number and the second of the day.
Public Sub ClockRead(ByRef Day As LongLong, ByRef Secs As LongLong)
    Dim t(0 To 6) As Long
    SysClock VarPtr(t(0))
    Day = DayNumber(t(0), t(1), t(2))
    Secs = (t(3) * 60 + t(4)) * 60 + t(5)
End Sub

' Timer in an expression.
Public Function TimerValue() As Double
    TimerValue = SysTimeOfDay() / 1000
End Function

' Sets the clock: T has the year, month, day, hour, minute, second and millisecond.
Private Sub SetClock(ByRef T() As Long)
    Dim e As Long
    If T(0) < 1 Or T(0) > 9999 Or T(1) < 1 Or T(1) > 12 Or T(2) < 1 Then RaiseNumber 5
    If T(2) > DaysInMonth(T(0), T(1)) Then RaiseNumber 5
    e = SysSetClock(VarPtr(T(0)))
    If e <> 0 Then RaiseNumber e
End Sub

Public Sub ClockSetDate(ByVal Day As LongLong)
    Dim t(0 To 6) As Long, y As LongLong, m As LongLong, d As LongLong
    DaySplit Day, y, m, d
    SysClock VarPtr(t(0))
    t(0) = y
    t(1) = m
    t(2) = d
    SetClock t
End Sub

Public Sub ClockSetTime(ByVal Secs As LongLong)
    Dim t(0 To 6) As Long
    SysClock VarPtr(t(0))
    t(3) = Secs \ 3600
    t(4) = (Secs \ 60) Mod 60
    t(5) = Secs Mod 60
    t(6) = 0
    SetClock t
End Sub

' ---------------------------------------------------------------- Date$ and Time$

Private Function Padded(ByVal N As LongLong, ByVal Width As Long) As String
    Padded = Right$("0000" & N, Width)
End Function

' Date$: "MM-DD-YYYY", or "YYYY-MM-DD" where the user's language is Chinese, Japanese or Korean.
Public Property Get DateText() As String
    Dim day As LongLong, secs As LongLong, y As LongLong, m As LongLong, d As LongLong, r As String
    ClockRead day, secs
    CalSplit day, y, m, d
    r = Padded(m, 2) & "-" & Padded(d, 2)
    If SysYearFirst() Then DateText = Padded(y, 4) & "-" & r Else DateText = r & "-" & Padded(y, 4)
End Property

Public Property Get TimeText() As String
    Dim day As LongLong, secs As LongLong
    ClockRead day, secs
    TimeText = Padded(secs \ 3600, 2) & ":" & Padded((secs \ 60) Mod 60, 2) & ":" & Padded(secs Mod 60, 2)
End Property

' One or two digits at I; error 5 when there is none.
Private Function Pair(ByVal S As String, ByRef I As LongLong) As Long
    If Not DigitAt(S, I) Then RaiseNumber 5
    Pair = Asc(Mid$(S, I, 1)) - 48
    I = I + 1
    If Not DigitAt(S, I) Then Exit Function
    Pair = Pair * 10 + Asc(Mid$(S, I, 1)) - 48
    I = I + 1
End Function

Private Function DigitAt(ByVal S As String, ByVal I As LongLong) As Boolean
    DigitAt = Mid$(S, I, 1) >= "0" And Mid$(S, I, 1) <= "9"
End Function

Private Function SkipBlanks(ByVal S As String, ByVal I As LongLong) As LongLong
    Do While Mid$(S, I, 1) = " " Or Mid$(S, I, 1) = vbTab
        I = I + 1
    Loop
    SkipBlanks = I
End Function

' The year at I: up to four digits. One or two are 1930 to 2029, or 14yy in the Hijri calendar.
Private Function ShortYear(ByVal S As String, ByRef I As LongLong) As Long
    ShortYear = Pair(S, I)
    If DigitAt(S, I) Then
        ShortYear = ShortYear * 100 + Pair(S, I)
    ElseIf CalendarNow() = 1 Then
        ShortYear = ShortYear + 1400
    ElseIf ShortYear < 30 Then
        ShortYear = ShortYear + 2000
    Else
        ShortYear = ShortYear + 1900
    End If
End Function

' Date$ = S: the month, the day and the year with "-" or "/" between them (the year first where Date$ gives it first).
Public Property Let DateText(ByVal S As String)
    Dim i As LongLong, y As LongLong, m As LongLong, d As LongLong, sep As String, first As Boolean
    first = SysYearFirst()
    i = SkipBlanks(S, 1)
    If first Then y = ShortYear(S, i) Else m = Pair(S, i)
    sep = Mid$(S, i, 1)
    If sep <> "-" And sep <> "/" Then RaiseNumber 5
    i = i + 1
    If first Then m = Pair(S, i) Else d = Pair(S, i)
    If Mid$(S, i, 1) <> sep Then RaiseNumber 5
    i = i + 1
    If first Then d = Pair(S, i) Else y = ShortYear(S, i)
    If SkipBlanks(S, i) <= Len(S) Then RaiseNumber 5
    If first And CalendarNow() = 0 And (y < 1980 Or y > 2099) Then RaiseNumber 5
    If y < 1 Or m < 1 Or m > 12 Or d < 1 Then RaiseNumber 5
    If d > CalMonthDays(y, m) Then RaiseNumber 5
    ClockSetDate CalNumber(y, m, d)
End Property

' Time$ = S: the hour, and the minutes and seconds after a ":".
Public Property Let TimeText(ByVal S As String)
    Dim i As LongLong, h As Long, mi As Long, sec As Long
    i = SkipBlanks(S, 1)
    h = Pair(S, i)
    If Mid$(S, i, 1) = ":" Then
        i = i + 1
        mi = Pair(S, i)
        If Mid$(S, i, 1) = ":" Then
            i = i + 1
            sec = Pair(S, i)
        End If
    End If
    If SkipBlanks(S, i) <= Len(S) Then RaiseNumber 5
    If h > 23 Or mi > 59 Or sec > 59 Then RaiseNumber 5
    ClockSetTime (h * 60 + mi) * 60 + sec
End Property
