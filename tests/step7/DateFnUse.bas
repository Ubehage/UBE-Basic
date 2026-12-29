Attribute VB_Name = "DateFnUse"
Option Explicit
' The date functions as UBE has them where they differ from VB6 or depend on the calendar: years as written, large numbers, exact
' steps, week numbers, Date$ and Time$, Timer, the Hijri calendar, one calendar for each thread. Prints what fails and the
' count. With "mem" the work is repeated, for looking at the memory. Nothing here sets the clock (ClockSet does).
Private mGood As Long, mBad As Long

Private Sub Check(ByVal What As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        mGood = mGood + 1
    Else
        mBad = mBad + 1
        Console.WriteLine What & ": " & Got & ", not " & Want
    End If
End Sub

Private Function Built(ByVal Y As Long, ByVal M As Long, ByVal D As Long) As String
    On Error Resume Next
    Built = DateSerial(Y, M, D)
    If Err.Number <> 0 Then Built = "e" & Err.Number
End Function

Private Function Added(ByVal Iv As String, ByVal N As Double, ByVal D As Date) As String
    On Error Resume Next
    Added = DateAdd(Iv, N, D)
    If Err.Number <> 0 Then Added = "e" & Err.Number
End Function

Private Sub Building()
    Check "s1", Built(26, 1, 1), "0026-01-01"
    Check "s2", Built(1, 1, 1), "0001-01-01"
    Check "s3", Built(0, 1, 1), "e5"
    Check "s4", Built(0, 13, 1), "0001-01-01"
    Check "s5", Built(1, 1, 0), "e5"
    Check "s6", Built(0, 1, 367), "0001-01-01"
    Check "s7", Built(-1, 25, 1), "0001-01-01"
    Check "s8", Built(-400, 1, 146098 + 366), "0001-01-01"
    Check "s9", Built(2000, 1, 40000), "2109-07-07"
    Check "s10", Built(9999, 12, 31), "9999-12-31"
    Check "s11", Built(9999, 12, 32), "e5"
    Check "s12", Built(2147483647, 2147483647, 2147483647), "e5"
    Check "s13", Built(-2147483647, -2147483647, -2147483647), "e5"
    Check "s14", Built(10000, -11, 0), "9998-12-31"
    Check "t1", TimeSerial(0, 0, 100000), "1899-12-31 03:46:40"
    Check "t2", TimeSerial(100000, -60, 0), "1911-05-28 15:00:00"
    On Error Resume Next
    Check "t3", TimeSerial(2000000000, 0, 0), "": Check "t3", Err.Number, 5
End Sub

Private Sub Adding()
    Dim d As Date, i As Long, bad As Long, e As Date
    d = #1/1/2000#
    Check "a1", Added("s", 3000000000#, d), "2095-01-24 05:20:00"
    Check "a2", Added("yyyy", 65536, d), "e5"
    Check "a3", Added("yyyy", -1999, d), "0001-01-01"
    Check "a4", Added("yyyy", -2000, d), "e5"
    Check "a5", Added("m", 7999# * 12 + 11, d), "9999-12-01"
    Check "a6", Added("m", 8000# * 12, d), "e5"
    Check "a7", Added("s", 1E+18, d), "e5"
    Check "a8", Added("ww", -1E+18, d), "e5"
    Check "a9", Added("s", 1E+20, d), "e6"
    Check "a10", Added("d", 1, #12/31/9999#), "e5"
    Check "a11", Added("s", 1, #12/31/9999 11:59:59 PM#), "e5"
    Check "a12", Added("n", -1, DateSerial(1, 1, 1)), "e5"
    Check "a13", Added("m", -1, #3/31/2000 1:02:03 AM#), "2000-02-29 01:02:03"
    ' steps in hours, minutes and seconds end on the same Date as one made at once
    For i = 0 To 100000 Step 37
        e = DateAdd("n", i, d)
        If e <> d + i \ 1440 + TimeSerial(0, i Mod 1440, 0) Then
            If e <> DateSerial(2000, 1, 1 + i \ 1440) + TimeSerial(0, i Mod 1440, 0) Then bad = bad + 1
        End If
        If DateAdd("n", -i, e) <> d Then bad = bad + 1
        If DateDiff("n", d, e) <> i Then bad = bad + 1
        e = DateAdd("s", -i * 100, #1/2/1900#)
        If DateAdd("s", i * 100, e) <> #1/2/1900# Then bad = bad + 1
        If DateDiff("s", e, #1/2/1900#) <> i * 100 Then bad = bad + 1
    Next
    Check "a14", bad, 0
    Check "a15", DateAdd("h", 1, #10:00:00 AM#) = #11:00:00 AM#, True
    ' a part of a second stays
    Check "a16", Abs(CDbl(DateAdd("h", 1, 1.123456)) - 1.123456 - 1 / 24) < 0.000000000001, True
    Check "a17", CDbl(DateAdd("h", 24, -0.50001)), "1.50001"
    Check "a18", CDbl(DateAdd("h", -48, 0.50001)), "-2.50001"
End Sub

Private Sub Differences()
    Dim a As Date, b As Date
    a = DateSerial(1, 1, 1): b = #12/31/9999 11:59:59 PM#
    Check "d1", DateDiff("s", a, b), "315537897599"
    Check "d2", DateDiff("n", b, a), "-5258964959"
    Check "d3", TypeName(DateDiff("s", a, b)) & TypeName(DateDiff("h", a, b)), "LongLongLong"
    Check "d4", DateDiff("h", #10:59:59 AM#, #11:00:00 AM#) & DateDiff("n", #10:59:01 AM#, #10:59:59 AM#), "10"
    Check "d5", DateDiff("ww", a, b), 521722
    Check "d6", DateDiff("yyyy", a, b) & " " & DateDiff("q", a, b) & " " & DateDiff("m", a, b), "9998 39995 119987"
End Sub

' Every day of 1583 to 2400 in its ISO week: the week number belongs to the year of the week's Thursday.
Private Sub Weeks()
    Dim d As Long, bad As Long, th As Date, w As Long
    For d = -115857 To 182986
        th = d - Weekday(d, vbMonday) + 4
        w = (DatePart("y", th) - 1) \ 7 + 1
        If DatePart("ww", d, vbMonday, vbFirstFourDays) <> w Then bad = bad + 1
    Next
    Check "w1", bad, 0
    Check "w2", DatePart("ww", #12/29/2003#, vbMonday, vbFirstFourDays), 1
    Check "w3", DatePart("ww", #12/31/9999#, vbMonday, vbFirstFourDays), 52
    Check "w4", DatePart("ww", DateSerial(1, 1, 1), vbTuesday, vbFirstFullWeek), 52
    Check "w5", DatePart("ww", DateSerial(1, 1, 1), vbMonday, vbFirstFourDays), 1
    w = Weekday(#12/27/2026#, vbUseSystemDayOfWeek)
    Check "w6", w >= 1 And w <= 7, True
    w = DatePart("ww", #1/1/2027#, vbUseSystemDayOfWeek, vbUseSystem)
    Check "w7", w = 1 Or w = 53 Or w = 52, True
End Sub

Private Sub TheClock()
    Dim v As Variant, d As Double, s As Single, a As Date, k As Long
    v = Timer
    Check "c1", TypeName(v) & TypeName(Timer) & TypeName((Timer)) & TypeName(DateTime.Timer), "SingleSingleSingleSingle"
    d = Timer
    Check "c2", Abs(d * 1000 - Int(d * 1000 + 0.5)) < 0.0001, True
    s = Timer
    Check "c3", s - d >= -0.01 And s - d < 1, True
    Do
        a = Now: v = Date$ & Time$ & Date & Time
        k = k + 1
    Loop While Now <> a And k < 100
    Check "c4", v, Format2(Month(a)) & "-" & Format2(Day(a)) & "-" & Year(a) & Format2(Hour(a)) & ":" & Format2(Minute(a)) & ":" & Format2(Second(a)) _
        & DateValue(a) & TimeValue(a)
    Check "c5", DateTime.Date$ = Date$ And DateTime.Date = Date, True
    ' in every calendar the same moment
    Calendar = vbCalHijri
    Do
        a = Now: v = Date$ & Time$ & Date
    Loop While Now <> a
    Check "c6", v, Format2(Month(a)) & "-" & Format2(Day(a)) & "-" & Year(a) & Format2(Hour(a)) & ":" & Format2(Minute(a)) & ":" & Format2(Second(a)) & DateValue(a)
    Calendar = vbCalGreg
    Check "c7", Abs(DateDiff("s", a, Now)) < 2, True
End Sub

Private Function Format2(ByVal N As Long) As String
    Format2 = Right$("0" & N, 2)
End Function

Private Function Reads(ByVal T As String) As String
    On Error Resume Next
    Reads = CDbl(CDate(T))
    If Err.Number <> 0 Then Reads = "e" & Err.Number
End Function

Private Sub Hijri()
    Dim n As Long, bad As Long, t As String, y As Long, m As Long, d As Long, py As Long, pm As Long, pd As Long
    Calendar = vbCalHijri
    Check "h1", CStr(#1/1/2000#), "1420-09-25"
    Check "h2", Reads("1440-01-01"), CDbl(#9/11/2018#)
    Check "h3", Reads("1448-1-1 12:00"), CDbl(#6/16/2026 12:00:00 PM#)
    Check "h4", Reads("16 Jun 2026"), CDbl(#6/16/2026#)
    Check "h5", Reads("1441-02-30") & Reads("1441-02-29"), "e1343766"
    Check "h6", Built(1, 1, 1) & " " & CDbl(DateSerial(1, 1, 1)), "0001-01-01 -466580"
    Check "h7", Built(1, 1, 0), "e5"
    Check "h8", CStr(#12/31/9999#), "9666-04-03"
    Check "h9", Built(9666, 4, 4), "e5"
    Check "h10", Reads("9666-04-04"), "e13"
    On Error Resume Next
    t = "": t = CStr(#1/1/600#): Check "h11", t & Err.Number, 5: Err.Clear
    y = 0: y = Year(#1/1/600#): Check "h12", y & Err.Number, "05": Err.Clear
    Calendar = 3: Check "h13", Err.Number & Calendar, 51
    On Error GoTo 0
    Check "h14", Added("m", 1, DateSerial(1441, 1, 30)), "1441-02-29"
    Check "h15", Added("yyyy", 1, DateSerial(1442, 12, 30)), "1443-12-29"
    ' day after day: the parts go on by one, and make the same day again
    py = 1: pm = 1: pd = 0
    For n = -466580 To 2958465 Step 1
        If n = -460000 Then n = -100: py = 0
        If n = 60000 Then n = 2900000: py = 0
        y = Year(n): m = Month(n): d = Day(n)
        If DateSerial(y, m, d) <> n Then bad = bad + 1
        If py <> 0 Then
            If d <> pd + 1 Then
                If d <> 1 Or pd < 29 Or m <> pm Mod 12 + 1 Or y <> py - (m = 1) Then bad = bad + 1
            ElseIf m <> pm Or y <> py Then
                bad = bad + 1
            End If
        End If
        py = y: pm = m: pd = d
    Next
    Check "h16", bad, 0
    Calendar = vbCalGreg
    Check "h17", CStr(#1/1/2000#), "2000-01-01"
End Sub

' Every day the calendar has.
Private Sub AllDays()
    Dim n As Long, bad As Long, y As Long, m As Long, d As Long, dd As Date
    For n = -693593 To 2958465 Step 3
        dd = n
        y = Year(dd): m = Month(dd): d = Day(dd)
        If DateSerial(y, m, d) <> dd Then bad = bad + 1
    Next
    Check "all days", bad, 0
End Sub

Private Function InThread(ByVal K As Long) As String
    Dim i As Long, bad As Long
    InThread = Calendar
    Calendar = K Mod 2
    For i = 1 To 20000
        If Year(36526) <> IIf(K Mod 2 = 1, 1420, 2000) Then bad = bad + 1
        If CStr(#1/1/2000#) <> IIf(K Mod 2 = 1, "1420-09-25", "2000-01-01") Then bad = bad + 1
    Next
    InThread = InThread & bad
End Function

Private Sub Threads()
    Dim t(1 To 6) As Thread, i As Long
    Calendar = vbCalHijri
    For i = 1 To 6
        Set t(i) = CallNew InThread(i)
    Next
    For i = 1 To 6
        t(i).Wait
        Check "thread" & i, t(i).Result, "00"
    Next
    Check "calendar of this thread", Calendar, 1
    Calendar = vbCalGreg
End Sub

' A value that is a reference, an element, a member.
Private Function ByRefYear(V As Variant) As Variant
    ByRefYear = Year(V)
End Function

Private Sub Values()
    Dim d As Date, v As Variant, a(1) As Variant, s As String, l As Long
    d = #2/29/2000 1:02:03 PM#: v = d: a(1) = d: s = "2000-02-29 13:02:03": l = d
    Check "v1", ByRefYear(d) & ByRefYear(v) & ByRefYear(a(1)) & ByRefYear(s) & ByRefYear(l), "20002000200020002000"
    v = Null
    Check "v2", IsNull(ByRefYear(v)) & IsNull(DateAdd("d", 1, v)) & IsNull(DateDiff("d", v, d)) & IsNull(Weekday(v)) & IsNull(DatePart("d", v)), "TrueTrueTrueTrueTrue"
    Check "v3", TypeName(Year(d)) & TypeName(Weekday(d)) & TypeName(DatePart("ww", d)) & TypeName(DateAdd("d", 1, d)) & TypeName(DateDiff("d", d, d)), _
        "IntegerIntegerIntegerDateLong"
    Check "v4", Month(d) & "/" & Day(d) & "/" & Hour(d) & "/" & Minute(d) & "/" & Second(d), "2/29/13/2/3"
End Sub

Private Sub All()
    Building
    Adding
    Differences
    TheClock
    Values
End Sub

Public Sub Main(): Console.Show
    Dim i As Long
    If Trim(Command) = "mem" Then
        For i = 1 To 1500
            All
        Next
        Console.WriteLine "rounds done, " & mBad & " failed"
        Exit Sub
    End If
    All
    Weeks
    Hijri
    AllDays
    Threads
    Console.WriteLine mGood & " passed, " & mBad & " failed"
End Sub
