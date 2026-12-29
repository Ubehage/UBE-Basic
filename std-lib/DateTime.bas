Attribute VB_Name = "DateTime"
' VB6's DateTime module (vb6-lang/12-dates-format.md): the clock, building and splitting dates, date arithmetic. A year is
' taken as written. Under Calendar = vbCalHijri years, months and days are those of the Hijri calendar.
Option Explicit

Public Enum VbDayOfWeek
    vbUseSystemDayOfWeek
    vbSunday
    vbMonday
    vbTuesday
    vbWednesday
    vbThursday
    vbFriday
    vbSaturday
End Enum

Public Enum VbFirstWeekOfYear
    vbUseSystem
    vbFirstJan1
    vbFirstFourDays
    vbFirstFullWeek
End Enum

Public Enum VbCalendar
    vbCalGreg
    vbCalHijri
End Enum

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

Private Enum Span
    ivYear = 1
    ivQuarter
    ivMonth
    ivDayOfYear
    ivDay
    ivWeekday
    ivWeek
    ivHour
    ivMinute
    ivSecond
End Enum

' ---------------------------------------------------------------- the clock (Date$ and Time$ are Clock.DateText and TimeText)

' Local time, in whole seconds.
Public Property Get Now() As Date
    Dim day As LongLong, secs As LongLong
    ClockRead day, secs
    Now = DateMake(day, secs)
End Property

Public Property Get Date() As Date
    Dim day As LongLong, secs As LongLong
    ClockRead day, secs
    Date = day
End Property

' Sets the system's date and keeps its time (error 70 without the right to).
Public Property Let Date(NewDate As Variant)
    Dim day As LongLong, secs As LongLong
    DateGiven NewDate, day, secs
    ClockSetDate day
End Property

Public Property Get Time() As Date
    Dim day As LongLong, secs As LongLong
    ClockRead day, secs
    Time = DateMake(0, secs)
End Property

Public Property Let Time(NewTime As Variant)
    Dim day As LongLong, secs As LongLong
    DateGiven NewTime, day, secs
    ClockSetTime secs
End Property

' Seconds since midnight, with milliseconds. (In an expression the compiler takes Clock.TimerValue, a Double that keeps
' them all; a Variant or a text gets this Single.)
Public Property Get Timer() As Single
    Timer = TimerValue()
End Property

' The calendar of the running thread.
Public Property Get Calendar() As VbCalendar
    Calendar = CalendarNow()
End Property

Public Property Let Calendar(ByVal NewCalendar As VbCalendar)
    CalendarSet NewCalendar
End Property

' The day and time of a String that reads as a date or of a Date; error 13 for any other value.
Private Sub DateGiven(V As Variant, ByRef Day As LongLong, ByRef Secs As LongLong)
    Dim b As Box, t As Variant, x As LongLong
    x = VarPlain(VarSeen(VarPtr(V), VarPtr(b)), VarPtr(t))
    Select Case MemInteger(x)
    Case 7: DateSplit VarToDate(x, 0), Day, Secs
    Case 8: If Not DateRead(MemLongLong(x + 8), Day, Secs) Then RaiseNumber 13
    Case Else: RaiseNumber 13
    End Select
End Sub

' ---------------------------------------------------------------- building dates

' A month outside 1 to 12 goes into other years, a day outside the month into other months.
Public Function DateSerial(ByVal Year As Long, ByVal Month As Long, ByVal Day As Long) As Date
    Dim k As LongLong, y As LongLong, n As LongLong
    k = CLngLng(Year) * 12 + Month - 1
    y = FloorDiv(k, 12)
    n = CalNumber(y, k - y * 12 + 1, 1) + Day - 1
    NeedDay n
    DateSerial = n
End Function

' The seconds as a part of a day; below 0 it is the plain negative number (as VB6).
Public Function TimeSerial(ByVal Hour As Long, ByVal Minute As Long, ByVal Second As Long) As Date
    Dim d As Double
    d = (CLngLng(Hour) * 3600 + CLngLng(Minute) * 60 + Second) / 86400
    If Not DateInRange(d) Then RaiseNumber 5
    TimeSerial = d
End Function

' The date in a text, without its time. (No number of days.)
Public Function DateValue(ByVal Date As String) As Date
    Dim day As LongLong, secs As LongLong
    If Not DateRead(StrPtr(Date), day, secs) Then RaiseNumber 13
    DateValue = day
End Function

Public Function TimeValue(ByVal Time As String) As Date
    Dim day As LongLong, secs As LongLong
    If Not DateRead(StrPtr(Time), day, secs) Then RaiseNumber 13
    TimeValue = DateMake(0, secs)
End Function

' ---------------------------------------------------------------- splitting dates

' The day and time (to the nearest second) of V in D; False when it is Null.
Private Function SplitOf(V As Variant, ByRef Day As LongLong, ByRef Secs As LongLong) As Boolean
    Dim d As Double
    If Not DateIn(V, d) Then Exit Function
    DateSplit d, Day, Secs
    SplitOf = True
End Function

Private Function DateIn(V As Variant, ByRef D As Double) As Boolean
    Dim b As Box, t As Variant, x As LongLong
    x = VarPlain(VarSeen(VarPtr(V), VarPtr(b)), VarPtr(t))
    If MemInteger(x) = 1 Then Exit Function
    D = VarToDate(x, 0)
    DateIn = True
End Function

Public Function Year(Date As Variant) As Variant
    Dim n As LongLong, s As LongLong
    If SplitOf(Date, n, s) Then Year = PartOf(ivYear, n, s) Else Year = Null
End Function

Public Function Month(Date As Variant) As Variant
    Dim n As LongLong, s As LongLong
    If SplitOf(Date, n, s) Then Month = PartOf(ivMonth, n, s) Else Month = Null
End Function

Public Function Day(Date As Variant) As Variant
    Dim n As LongLong, s As LongLong
    If SplitOf(Date, n, s) Then Day = PartOf(ivDay, n, s) Else Day = Null
End Function

Public Function Hour(Time As Variant) As Variant
    Dim n As LongLong, s As LongLong
    If SplitOf(Time, n, s) Then Hour = PartOf(ivHour, n, s) Else Hour = Null
End Function

Public Function Minute(Time As Variant) As Variant
    Dim n As LongLong, s As LongLong
    If SplitOf(Time, n, s) Then Minute = PartOf(ivMinute, n, s) Else Minute = Null
End Function

Public Function Second(Time As Variant) As Variant
    Dim n As LongLong, s As LongLong
    If SplitOf(Time, n, s) Then Second = PartOf(ivSecond, n, s) Else Second = Null
End Function

Private Function PartOf(ByVal Iv As Span, ByVal N As LongLong, ByVal S As LongLong) As Integer
    Dim y As LongLong, m As LongLong, d As LongLong
    Select Case Iv
    Case ivHour: PartOf = S \ 3600
    Case ivMinute: PartOf = (S \ 60) Mod 60
    Case ivSecond: PartOf = S Mod 60
    Case Else
        CalSplit N, y, m, d
        Select Case Iv
        Case ivYear: PartOf = y
        Case ivQuarter: PartOf = (m + 2) \ 3
        Case ivMonth: PartOf = m
        Case ivDay: PartOf = d
        Case ivDayOfYear: PartOf = N - CalNumber(y, 1, 1) + 1
        End Select
    End Select
End Function

' 1 to 7, counted from FirstDayOfWeek.
Public Function Weekday(Date As Variant, Optional ByVal FirstDayOfWeek As VbDayOfWeek = vbSunday) As Variant
    Dim n As LongLong, s As LongLong
    If Not SplitOf(Date, n, s) Then Weekday = Null: Exit Function
    Weekday = CInt(WeekdayOf(n, FirstDayUsed(FirstDayOfWeek)))
End Function

Public Function DatePart(ByVal Interval As String, Date As Variant, Optional ByVal FirstDayOfWeek As VbDayOfWeek = vbSunday, _
    Optional ByVal FirstWeekOfYear As VbFirstWeekOfYear = vbFirstJan1) As Variant
    Dim n As LongLong, s As LongLong, iv As Span
    If IsNull(Date) Then DatePart = Null: Exit Function
    iv = IntervalOf(Interval)
    If Not SplitOf(Date, n, s) Then DatePart = Null: Exit Function
    Select Case iv
    Case ivWeekday: DatePart = CInt(WeekdayOf(n, FirstDayUsed(FirstDayOfWeek)))
    Case ivWeek: DatePart = CInt(WeekOfYear(n, FirstDayUsed(FirstDayOfWeek), FirstWeekUsed(FirstWeekOfYear)))
    Case Else: DatePart = PartOf(iv, n, s)
    End Select
End Function

' ---------------------------------------------------------------- calculating

' The interval a text names, in any case; error 5 for any other text.
Private Function IntervalOf(ByVal S As String) As Span
    Select Case LCase(S)
    Case "yyyy": IntervalOf = ivYear
    Case "q": IntervalOf = ivQuarter
    Case "m": IntervalOf = ivMonth
    Case "y": IntervalOf = ivDayOfYear
    Case "d": IntervalOf = ivDay
    Case "w": IntervalOf = ivWeekday
    Case "ww": IntervalOf = ivWeek
    Case "h": IntervalOf = ivHour
    Case "n": IntervalOf = ivMinute
    Case "s": IntervalOf = ivSecond
    Case Else: RaiseNumber 5
    End Select
End Function

' Date and Number intervals. Months and years keep the day where the month has it, else take the month's last day. Number loses
' its fraction.
Public Function DateAdd(ByVal Interval As String, ByVal Number As Double, Date As Variant) As Variant
    Dim d As Double, n As LongLong, iv As Span, day As LongLong, secs As LongLong
    n = Fix(Number)
    If Not DateIn(Date, d) Then DateAdd = Null: Exit Function
    iv = IntervalOf(Interval)
    ' (no interval is shorter than a second: more of them leave the range)
    If n > 400000000000^ Or n < -400000000000^ Then RaiseNumber 5
    Select Case iv
    Case ivYear: DateAdd = AddMonths(d, n * 12)
    Case ivQuarter: DateAdd = AddMonths(d, n * 3)
    Case ivMonth: DateAdd = AddMonths(d, n)
    Case ivDayOfYear, ivDay, ivWeekday: DateAdd = AddDays(d, n)
    Case ivWeek: DateAdd = AddDays(d, n * 7)
    Case ivHour: DateAdd = AddSeconds(d, n, 3600)
    Case ivMinute: DateAdd = AddSeconds(d, n, 60)
    Case ivSecond: DateAdd = AddSeconds(d, n, 1)
    End Select
End Function

Private Function AddMonths(ByVal D As Double, ByVal N As LongLong) As Date
    Dim day As LongLong, secs As LongLong, y As LongLong, m As LongLong, dd As LongLong
    DateSplit D, day, secs
    CalSplit day, y, m, dd
    N = N + y * 12 + m - 1
    If N < 12 Or N >= 120000 Then RaiseNumber 5
    y = N \ 12
    m = N Mod 12 + 1
    If dd > CalMonthDays(y, m) Then dd = CalMonthDays(y, m)
    day = CalNumber(y, m, dd)
    NeedDay day
    AddMonths = DateMake(day, secs)
End Function

Private Function AddDays(ByVal D As Double, ByVal N As LongLong) As Date
    Dim w As Double, f As Double
    w = Fix(D)
    f = Abs(D - w)
    N = N + w
    NeedDay N
    If N < 0 Then AddDays = N - f Else AddDays = N + f
End Function

' A date of a whole second gets its result by counting seconds, so it equals the same date made in another way.
Private Function AddSeconds(ByVal D As Double, ByVal N As LongLong, ByVal Unit As LongLong) As Date
    Dim day As LongLong, secs As LongLong, w As Double, r As Double
    DateSplit D, day, secs
    If DateMake(day, secs) = D Then
        secs = secs + N * Unit
        N = FloorDiv(secs, 86400)
        day = day + N
        NeedDay day
        AddSeconds = DateMake(day, secs - N * 86400)
        Exit Function
    End If
    w = Fix(D)
    r = w + Abs(D - w) + N * Unit / 86400
    w = Int(r)
    If w < -693593 Or w > 2958465 Then RaiseNumber 5
    If w < 0 Then AddSeconds = w - (r - w) Else AddSeconds = r
End Function

' How many borders of the interval lie between Date1 and Date2: from 10:59 to 11:00 is one hour. (w: whole sevens of days.)
Public Function DateDiff(ByVal Interval As String, Date1 As Variant, Date2 As Variant, _
    Optional ByVal FirstDayOfWeek As VbDayOfWeek = vbSunday, Optional ByVal FirstWeekOfYear As VbFirstWeekOfYear = vbFirstJan1) As Variant
    Dim n1 As LongLong, s1 As LongLong, n2 As LongLong, s2 As LongLong, r As LongLong, f As LongLong
    If IsNull(Date1) Or IsNull(Date2) Then DateDiff = Null: Exit Function
    If Not SplitOf(Date1, n1, s1) Then DateDiff = Null: Exit Function
    If Not SplitOf(Date2, n2, s2) Then DateDiff = Null: Exit Function
    Select Case IntervalOf(Interval)
    Case ivYear: r = MonthOfDay(n2, 12) - MonthOfDay(n1, 12)
    Case ivQuarter: r = MonthOfDay(n2, 3) - MonthOfDay(n1, 3)
    Case ivMonth: r = MonthOfDay(n2, 1) - MonthOfDay(n1, 1)
    Case ivDayOfYear, ivDay: r = n2 - n1
    Case ivWeekday: r = (n2 - n1) \ 7
    Case ivWeek
        f = FirstDayUsed(FirstDayOfWeek)
        r = FloorDiv(n2 - f, 7) - FloorDiv(n1 - f, 7)
    Case ivHour: r = (n2 - n1) * 24 + s2 \ 3600 - s1 \ 3600
    Case ivMinute: r = (n2 - n1) * 1440 + s2 \ 60 - s1 \ 60
    Case ivSecond: r = (n2 - n1) * 86400 + s2 - s1
    End Select
    If r > 2147483647 Or r < -2147483648^ Then DateDiff = r Else DateDiff = CLng(r)
End Function

' The number of the month of day N, counted from the year 0, in groups of Size months.
Private Function MonthOfDay(ByVal N As LongLong, ByVal Size As LongLong) As LongLong
    Dim y As LongLong, m As LongLong, d As LongLong
    CalSplit N, y, m, d
    MonthOfDay = (y * 12 + m - 1) \ Size
End Function
