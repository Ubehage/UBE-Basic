Attribute VB_Name = "DateFns"
Option Explicit
' The date functions of the DateTime module. VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m115-date-functions holds VB6's). A Date is written as its Double. Nothing here sets the clock, and
' nothing depends on the PC's locale.
Private Const DATES As Long = 14
Private mLine As String

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Sub Head(ByVal Text As String)
    mLine = Text & ":"
    Err.Clear
End Sub

Private Sub Done1()
    W mLine
End Sub

Private Function Dots(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        If Mid$(Text, i, 1) = "," Then Mid$(Text, i, 1) = "."
    Next
    Dots = Text
End Function

Private Function Show(ByVal V As Variant) As String
    Dim s As String
    If VarType(V) = 1 Then Show = "Null": Exit Function
    If VarType(V) = 11 Then
        If V Then Show = "T" Else Show = "F"
        Exit Function
    End If
    If VarType(V) = 7 Then s = CDbl(V) Else s = V
    Show = Mid$("EmNuI L F D C DaS ObErB VaUnDe    Y       L ", VarType(V) * 2 + 1, 2)
    Show = Trim$(Show) & Dots(s)
End Function

Private Sub Add(ByVal V As Variant)
    If Err.Number <> 0 Then
        mLine = mLine & " e" & Err.Number
        Err.Clear
    Else
        mLine = mLine & " " & Show(V)
    End If
End Sub

Private Function TheDate(ByVal N As Long) As Date
    Select Case N
    Case 1: TheDate = #1/15/2000 1:30:00 PM#
    Case 2: TheDate = #6:00:00 AM#
    Case 3: TheDate = CDate(-1.25)
    Case 4: TheDate = #12/31/9999 11:59:59 PM#
    Case 5: TheDate = 0
    Case 6: TheDate = #2/29/2000#
    Case 7: TheDate = #1/31/2001 12:00:01 AM#
    Case 8: TheDate = #12/31/2003 11:59:59 PM#
    Case 9: TheDate = #1/1/2004#
    Case 10: TheDate = 36526 + 0.6 / 86400
    Case 11: TheDate = 36525 + 86399.7 / 86400
    Case 12: TheDate = CDate(-36525.75)
    Case 13: TheDate = #3/1/1900 8:15:45 AM#
    Case 14: TheDate = #1/1/100#
    End Select
End Function

Private Function Iv(ByVal N As Long) As String
    Iv = Choose(N, "yyyy", "q", "m", "y", "d", "w", "ww", "h", "n", "s", "YYYY", "WW", "N")
End Function

Private Sub Building()
    Dim y As Long, m As Long, d As Long, r As Variant, ys As Variant, ms As Variant, ds As Variant, i As Long, j As Long
    On Error Resume Next
    ys = Array(100, 101, 1583, 1899, 1900, 1999, 2000, 2001, 9998, 9999, 10000)
    ms = Array(-32768, -23, -12, -11, -1, 0, 1, 2, 3, 12, 13, 14, 25, 32767)
    ds = Array(-32768, -400, -31, -1, 0, 1, 28, 29, 30, 31, 32, 60, 365, 366, 367, 32767)
    For i = 0 To 10
        For j = 0 To 13
            Head "DateSerial " & ys(i) & " " & ms(j)
            For d = 0 To 15
                r = Empty: r = DateSerial(ys(i), ms(j), ds(d)): Add r
            Next
            Done1
        Next
    Next
    For i = -26 To 50 Step 7
        For j = -61 To 1500 Step 223
            Head "TimeSerial" & Str$(i) & Str$(j)
            For d = -7200 To 9000 Step 1777
                r = Empty: r = TimeSerial(i, j, d): Add r
            Next
            Done1
        Next
    Next
    Head "TimeSerial far"
    r = Empty: r = TimeSerial(32767, 0, 0): Add r
    r = Empty: r = TimeSerial(-32768, -32768, -32768): Add r
    r = Empty: r = TimeSerial(23, 59, 59): Add r
    Done1
End Sub

Private Sub Splitting()
    Dim i As Long, k As Long, f As Long, r As Variant, d As Date, v As Variant
    On Error Resume Next
    For i = 1 To DATES
        d = TheDate(i)
        Head "parts" & Str$(i)
        r = Empty: r = Year(d): Add r
        r = Empty: r = Month(d): Add r
        r = Empty: r = Day(d): Add r
        r = Empty: r = Hour(d): Add r
        r = Empty: r = Minute(d): Add r
        r = Empty: r = Second(d): Add r
        For k = -1 To 8
            If k <> 0 Then r = Empty: r = Weekday(d, k): Add r
        Next
        r = Empty: r = Weekday(d): Add r
        Done1
        Head "DatePart" & Str$(i)
        For k = 1 To 13
            r = Empty: r = DatePart(Iv(k), d): Add r
        Next
        Done1
        For f = 1 To 7
            Head "weeks" & Str$(i) & Str$(f)
            r = Empty: r = DatePart("w", d, f): Add r
            r = Empty: r = DatePart("ww", d, f): Add r
            r = Empty: r = DatePart("ww", d, f, 2): Add r
            r = Empty: r = DatePart("ww", d, f, 3): Add r
            Done1
        Next
    Next
    ' every second of a few minutes keeps its parts
    k = 0
    For i = 0 To 86399 Step 7
        d = 36526 + i / 86400
        If Hour(d) * 3600& + Minute(d) * 60 + Second(d) <> i Then k = k + 1
        d = -36526 - i / 86400
        If Hour(d) * 3600& + Minute(d) * 60 + Second(d) <> i Then k = k + 1
    Next
    Head "seconds": Add k: Done1
End Sub

Private Function WeekStart(ByVal y As Long, ByVal fdow As Long, ByVal fwoy As Long) As Double
    Dim j1 As Double, wd As Long, s As Double
    j1 = DateSerial(y, 1, 1)
    wd = Weekday(j1, fdow)
    s = j1 - (wd - 1)
    Select Case fwoy
    Case 1: WeekStart = s
    Case 2: If 8 - wd >= 4 Then WeekStart = s Else WeekStart = s + 7
    Case 3: If wd = 1 Then WeekStart = s Else WeekStart = s + 7
    End Select
End Function

' The right number of the week (VB6 counts some wrong).
Private Function RefWeek(ByVal d As Double, ByVal fdow As Long, ByVal fwoy As Long) As Long
    Dim y As Long, s As Double
    y = Year(d)
    If fwoy = 2 Then
        If d >= WeekStart(y + 1, fdow, fwoy) Then RefWeek = 1: Exit Function
    End If
    s = WeekStart(y, fdow, fwoy)
    If d < s Then s = WeekStart(y - 1, fdow, fwoy)
    RefWeek = Int((d - s) / 7) + 1
End Function

Private Sub Weeks()
    Dim f As Long, k As Long, d As Double, bad As Long, sum As Double, w1 As Long
    For f = 1 To 7
        For k = 1 To 3
            bad = 0: sum = 0
            For d = 32874 To 47848
                w1 = DatePart("ww", d, f, k)
                If w1 <> RefWeek(d, f, k) Then
                    bad = bad + 1
                    If bad < 4 Then Head "wrong week": Add d: Add w1: Done1
                Else
                    sum = sum + w1 * (d - 32000)
                End If
            Next
            Head "all weeks" & Str$(f) & Str$(k): Add bad
            If k = 1 Then Add sum
            Done1
        Next
    Next
End Sub

Private Sub Adding()
    Dim i As Long, k As Long, n As Long, r As Variant, ns As Variant
    On Error Resume Next
    ns = Array(0, 1, -1, 1.9, -1.9, 2, 11, -13, 25, 100, -400, 40000, -70000, 3000000)
    For i = 1 To DATES
        For k = 1 To 13
            Head "DateAdd" & Str$(i) & " " & Iv(k)
            For n = 0 To 13
                r = Empty: r = DateAdd(Iv(k), ns(n), TheDate(i))
                If (k = 1 Or k = 11) And Abs(ns(n)) > 32767 And Err.Number = 0 Then r = "wrapped"
                If Err.Number = 0 And (k >= 8 And k <= 10 Or k = 13) And VarType(r) = 7 Then r = CDbl(CLng(CDbl(r) * 1000)) / 1000
                Add r
            Next
            Done1
        Next
    Next
End Sub

Private Sub Differences()
    Dim i As Long, j As Long, k As Long, f As Long, r As Variant
    On Error Resume Next
    For i = 1 To DATES
        For j = 1 To DATES
            Head "DateDiff" & Str$(i) & Str$(j)
            For k = 1 To 13
                r = Empty: r = DateDiff(Iv(k), TheDate(i), TheDate(j)): Add r
            Next
            Done1
        Next
        Head "week borders" & Str$(i)
        For f = 1 To 7
            For j = 1 To 9
                r = Empty: r = DateDiff("ww", TheDate(i), TheDate(j), f, 3): Add r
            Next
        Next
        Done1
    Next
End Sub

Private Sub Arguments()
    Dim r As Variant, v As Variant, e As Variant, d As Date, n As Long, s As String
    On Error Resume Next
    d = #1/15/2000 1:30:00 PM#
    v = Array(Null, Empty, "2000-01-05 10:11:12", "36540.5", "abc", "", 36540, 5.75, True, CByte(9), CCur(3.25), CSng(1.5), CDec(2.75), 3000000, CVErr(5))
    For n = 0 To 14
        If n <> 3 Then
        Head "value" & Str$(n)
        r = Empty: r = Year(v(n)): Add r
        r = Empty: r = Month(v(n)): Add r
        r = Empty: r = Day(v(n)): Add r
        r = Empty: r = Hour(v(n)): Add r
        r = Empty: r = Minute(v(n)): Add r
        r = Empty: r = Second(v(n)): Add r
        r = Empty: r = Weekday(v(n)): Add r
        r = Empty: r = DatePart("d", v(n)): Add r
        r = Empty: r = DateAdd("d", 1, v(n)): Add r
        r = Empty: r = DateDiff("d", v(n), d): Add r
        r = Empty: r = DateDiff("d", d, v(n)): Add r
        Done1
        End If
    Next
    Head "what is looked at first"
    r = Empty: r = DateAdd("mm", 1, Null): Add r
    r = Empty: r = DateAdd("mm", 1, "abc"): Add r
    r = Empty: r = DateAdd("d", 1, "abc"): Add r
    r = Empty: r = DateAdd("mm", 1E+30, d): Add r
    r = Empty: r = DateAdd("d", 1E+30, Null): Add r
    r = Empty: r = DateAdd("", 1, d): Add r
    r = Empty: r = DateAdd(" d", 1, d): Add r
    r = Empty: r = DateDiff("mm", Null, d): Add r
    r = Empty: r = DateDiff("mm", d, Null): Add r
    r = Empty: r = DateDiff("mm", "abc", Null): Add r
    r = Empty: r = DateDiff("mm", Null, "abc"): Add r
    r = Empty: r = DateDiff("mm", "abc", d): Add r
    r = Empty: r = DateDiff("ww", d, d, 9): Add r
    r = Empty: r = DateDiff("ww", Null, d, 9): Add r
    r = Empty: r = DateDiff("ww", d, d, 1, 9): Add r
    r = Empty: r = DateDiff("d", d, d, 9, 9): Add r
    r = Empty: r = DatePart("mm", Null): Add r
    r = Empty: r = DatePart("mm", "abc"): Add r
    r = Empty: r = DatePart("w", d, 9): Add r
    r = Empty: r = DatePart("w", d, 1, 9): Add r
    r = Empty: r = DatePart("ww", d, 1, 9): Add r
    r = Empty: r = DatePart("ww", d, 9, 1): Add r
    r = Empty: r = DatePart("d", d, 9, 9): Add r
    r = Empty: r = DatePart("ww", Null, 9, 9): Add r
    r = Empty: r = Weekday(Null, 9): Add r
    r = Empty: r = Weekday("abc", 9): Add r
    Done1
    Head "names"
    r = Empty: r = DateSerial(Day:=3, Month:=2, Year:=2001): Add r
    r = Empty: r = TimeSerial(Second:=3, Minute:=2, Hour:=1): Add r
    r = Empty: r = Weekday(Date:=d, FirstDayOfWeek:=vbTuesday): Add r
    r = Empty: r = DateAdd(Number:=2, Interval:="m", Date:=d): Add r
    r = Empty: r = DateDiff("ww", Date2:=d + 30, Date1:=d, FirstDayOfWeek:=vbFriday): Add r
    r = Empty: r = DatePart("ww", d, FirstWeekOfYear:=vbFirstFullWeek): Add r
    r = Empty: r = Year(Date:=d): Add r
    r = Empty: r = Hour(Time:=d): Add r
    Done1
    Head "constants"
    r = vbUseSystemDayOfWeek & vbSunday & vbMonday & vbTuesday & vbWednesday & vbThursday & vbFriday & vbSaturday: Add r
    r = vbUseSystem & vbFirstJan1 & vbFirstFourDays & vbFirstFullWeek & vbCalGreg & vbCalHijri: Add r
    Done1
    Head "DateValue"
    r = Empty: r = DateValue("2026-01-05"): Add r
    r = Empty: r = DateValue("2026-1-5 13:45"): Add r
    r = Empty: r = DateValue("13:45"): Add r
    r = Empty: r = DateValue("45000"): Add r
    r = Empty: r = DateValue(""): Add r
    r = Empty: r = DateValue(Null): Add r
    r = Empty: r = DateValue("2026-02-30"): Add r
    r = Empty: r = TimeValue("2026-01-05"): Add r
    r = Empty: r = TimeValue("2026-1-5 13:45:10"): Add r
    r = Empty: r = TimeValue("23:59:59"): Add r
    r = Empty: r = TimeValue("24:00"): Add r
    r = Empty: r = TimeValue(Null): Add r
    Done1
End Sub

Private Sub TheClock()
    Dim a As Date, b As Date, i As Long, ok As Long, r As Variant, t As Single, s As String
    Head "clock"
    Add TypeName(Now): Add TypeName(Date): Add TypeName(Time): Add TypeName(Timer): Add TypeName(Date$): Add TypeName(Time$)
    r = Timer: Add TypeName(r)
    Add Len(Date$): Add Len(Time$): Add Mid$(Date$, 3, 1): Add Mid$(Time$, 3, 1)
    For i = 1 To 20
        a = Now
        If Date + Time - a < 0.00002 And Date + Time >= a - 0.000001 Then ok = ok + 1
        If Abs(Timer - Time * 86400#) < 1.01 Then ok = ok + 1
        If Date = Int(CDbl(Now)) Then ok = ok + 1
        If Abs(CDbl(a) * 86400 - Int(CDbl(a) * 86400 + 0.5)) < 0.0001 Then ok = ok + 1
        If Date$ = Right$("0" & Month(Date), 2) & "-" & Right$("0" & Day(Date), 2) & "-" & Year(Date) Then ok = ok + 1
        If Left$(Time$, 2) = Right$("0" & Hour(Time), 2) Then ok = ok + 1
        t = Timer
        If Timer - t >= -0.01 And Timer - t < 1 Then ok = ok + 1
    Next
    Add ok
    Done1
End Sub

Private Sub Hijri()
    Dim i As Long, k As Long, d As Double, r As Variant, y As Long, m As Long, sum As Double, dd As Date
    On Error Resume Next
    Head "Calendar"
    Add Calendar
    Calendar = 2: Add Calendar
    Calendar = -1: Add Calendar
    Calendar = vbCalHijri: Add Calendar
    Done1
    For i = 1 To 40
        d = i * 1571 + 0.25
        Head "Hijri" & Str$(i)
        r = Empty: r = Year(d): Add r
        r = Empty: r = Month(d): Add r
        r = Empty: r = Day(d): Add r
        For k = 1 To 7
            r = Empty: r = DatePart(Iv(k), d): Add r
        Next
        For k = 1 To 7
            r = Empty: r = DateAdd(Iv(k), 5, d): Add r
            r = Empty: r = DateAdd(Iv(k), -14, d): Add r
            r = Empty: r = DateDiff(Iv(k), d, 40000): Add r
        Next
        Done1
    Next
    For y = 1318 To 1500 Step 13
        For m = -5 To 15 Step 4
            Head "Hijri DateSerial" & Str$(y) & Str$(m)
            For k = -30 To 60 Step 15
                r = Empty: r = DateSerial(y, m, k): Add r
            Next
            Done1
        Next
    Next
    For i = 1 To 60000
        sum = sum + Day(i) * 3# + Month(i) * 500# + Year(i) * (i Mod 7)
    Next
    Head "Hijri days": Add sum: Done1
    Head "Hijri dates"
    For i = 1 To DATES
        r = Empty: r = Year(TheDate(i)): Add r
        r = Empty: r = Month(TheDate(i)): Add r
        r = Empty: r = Day(TheDate(i)): Add r
    Next
    Done1
    Head "Hijri text"
    r = Empty: r = DateValue("1440-01-01"): Add r
    r = Empty: r = DateValue("1441-02-29"): Add r
    r = Empty: r = DateValue("1441-02-30"): Add r
    r = Empty: r = DateValue("1441-01-30"): Add r
    r = Empty: r = DateValue("1441-01-31"): Add r
    r = Empty: r = DateValue("1442-12-30"): Add r
    r = Empty: r = DateValue("1441-12-30"): Add r
    Done1
    Calendar = vbCalGreg
End Sub

Private Sub All()
    Building
    Splitting
    Weeks
    Adding
    Differences
    Arguments
    TheClock
    Hijri
End Sub

Public Sub Main(): Console.Show
#If UBE Then
    All
#Else
    Open App.Path & "\results.txt" For Output As #1
    All
    Close #1
#End If
End Sub
