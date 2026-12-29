Attribute VB_Name = "DateUse"
Option Explicit
' Dates as UBE has them: text, literals, constants, every place a Date can be kept, the range, threads. Prints what fails and
' the count. With "mem" the work is repeated, for looking at the memory.
Private Const C1 As Date = #2/29/2000#
Private Const C2 = #1/2/2003 1:30:00 PM#
Private Const T1 As String = C2
Private Const T2 = "on " & #12/11/2026 2:30:05 PM#
Private Const T3 = #1:00:00 AM# & "|" & #12:00:00 AM# & "|" & #1/1/26# & "|" & #1/1/0026#
Private Const C3 As Date = "2026-12-11 14:30:05"
Private Const C4 As Date = "26 Dec 2026"
Private Const C5 As Date = "36540.5"
Private Const D1 As Long = #1/3/2000# - #1/1/2000#
Private Const B1 = #1/3/2000# > #1/1/2000#
Private Const C6 = -#6:00:00 AM#
Private Const T4 = C6 - 1

Private Enum Days
    First = #1/1/2000#
    After
End Enum

Private Type Rec
    N As Byte
    D As Date
    A(1 To 3) As Date
    S As String
End Type

Private mD As Date, mA(0 To 2) As Date, mR As Rec
Private mGood As Long, mBad As Long

Private Sub Check(ByVal What As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        mGood = mGood + 1
    Else
        mBad = mBad + 1
        Console.WriteLine What & ": " & Got & ", not " & Want
    End If
End Sub

Private Function ReadText(ByVal T As String) As String
    Dim d As Date
    On Error Resume Next
    d = T
    If Err.Number <> 0 Then ReadText = "e" & Err.Number Else ReadText = d
    If IsDate(T) <> (Err.Number = 0) Then ReadText = ReadText & " IsDate " & IsDate(T)
End Function

Private Sub Reads(ByVal T As String, ByVal Want As String)
    Check "read '" & T & "'", ReadText(T), Want
End Sub

Private Sub Texts()
    Reads "2026-12-11", "2026-12-11"
    Reads "2026-1-5", "2026-01-05"
    Reads "  2026-1-5 9:5  ", "2026-01-05 09:05:00"
    Reads "2026-12-11 14:30:05", "2026-12-11 14:30:05"
    Reads "0001-01-01", "0001-01-01"
    Reads "0001-01-01 23:59:59", "0001-01-01 23:59:59"
    Reads "9999-12-31 23:59:59", "9999-12-31 23:59:59"
    Reads "0026-02-28", "0026-02-28"
    Reads "0000-01-01", "e13"
    Reads "1899-12-30", "00:00:00"
    Reads "1899-12-30 13:00", "13:00:00"
    Reads "1899-12-29 06:00", "1899-12-29 06:00:00"
    Reads "1899-12-31", "1899-12-31"
    Reads "13:45", "13:45:00"
    Reads "0:0", "00:00:00"
    Reads "23:59:59", "23:59:59"
    Reads "24:00", "e13"
    Reads "12:60", "e13"
    Reads "12:30:60", "e13"
    Reads "12:30:30.5", "e13"
    Reads "1 PM", "e13"
    Reads "26 Dec 2026", "2026-12-26"
    Reads "26-dec-2026", "2026-12-26"
    Reads "December 26, 2026", "2026-12-26"
    Reads "Dec 26 2026", "2026-12-26"
    Reads "may 1 2026 12:15", "2026-05-01 12:15:00"
    Reads "1 SEPTEMBER 2026", "2026-09-01"
    Reads "1 Sept 2026", "e13"
    Reads "26 Dezember 2026", "e13"
    Reads "26Dec2026", "e13"
    Reads "26 Dec 26", "e13"
    Reads "Dec 2026", "e13"
    Reads "1/2/2003", "e13"
    Reads "2026/12/11", "e13"
    Reads "2026-13-01", "e13"
    Reads "2026-02-29", "e13"
    Reads "2024-02-29", "2024-02-29"
    Reads "1900-02-29", "e13"
    Reads "2000-02-29", "2000-02-29"
    Reads "2026-04-31", "e13"
    Reads "2026-12-11T14:30", "e13"
    Reads "2026-12-11  14:30", "e13"
    Reads "2026-12-11 ", "2026-12-11"
    Reads "26-12-11", "e13"
    Reads "12026-12-11", "e13"
    Reads "2026-12-11x", "e13"
    Reads "2026-12", "e13"
    Reads "2026-", "1894-06-13 IsDate False"      ' (the number -2026)
    Reads "", "e13"
    Reads " ", "e13"
    Reads "Dec", "e13"
    Reads "2026-12-11" & Chr$(0) & "x", "2026-12-11"
    ' a number of days is a Date, but no date for IsDate
    Reads "36540.5", "2000-01-15 12:00:00 IsDate False"
    Reads "-1.25", "1899-12-29 06:00:00 IsDate False"
    Reads "2958465", "9999-12-31 IsDate False"
    Reads "2958466", "e13"
    Reads "-693594", "e13"
    Reads "1E400", "e13"
End Sub

Private Sub Literals()
    Dim d As Date
    Check "l1", #1/2/2003#, "2003-01-02"
    Check "l2", #13/1/2003#, "2003-01-13"
    Check "l3", #2003-1-2#, "2003-01-02"
    Check "l4", #January 2, 2003#, "2003-01-02"
    Check "l5", #2 Jan 2003 1:30 PM#, "2003-01-02 13:30:00"
    Check "l6", #1/2/49# & #1/2/50#, "2049-01-021950-01-02"
    Check "l7", #12:00:00 AM# & #12:00 PM# & #1 am# & #11:59:59 p#, "00:00:0012:00:0001:00:0023:59:59"
    Check "l8", #13:30#, "13:30:00"
    Check "l9", #1-2-2003#, "2003-01-02"
    Check "l10", #12/31/9999 11:59:59 PM#, "9999-12-31 23:59:59"
    Check "l11", # 1/2/2003 #, "2003-01-02"
    Check "l12", CDbl(#1/2/2003 6:00:00 AM#), "37623.25"
    Check "l13", CDbl(#12/29/1899 6:00:00 AM#), "-1.25"
    Check "l14", TypeName(#1/2/2003#) & VarType(#1/2/2003#), "Date7"
    d = #1/2/2003#: Check "l15", d, "2003-01-02"
    Check "l16", -#6:00:00 AM#, "06:00:00"
    Check "l17", CDbl(-#6:00:00 AM#), "-0.25"
    Check "c1", C1, "2000-02-29"
    Check "c2", C2 & TypeName(C2), "2003-01-02 13:30:00Date"
    Check "c3", T1, "2003-01-02 13:30:00"
    Check "c4", T2, "on 2026-12-11 14:30:05"
    Check "c5", T3, "01:00:00|00:00:00|2026-01-01|0026-01-01"
    Check "c6", C3 & "|" & C4 & "|" & C5, "2026-12-11 14:30:05|2026-12-26|2000-01-15 12:00:00"
    Check "c7", D1 & B1, "2True"
    Check "c8", T4 & TypeName(T4) & CDbl(T4), "1899-12-29 06:00:00Date-1.25"
    Check "c9", Days.After & "", "36527"
End Sub

' The text of every kind of day, and back: constants and run time agree.
Private Sub RoundTrips()
    Dim n As Long, d As Date, e As Date, bad As Long, k As Long, last As String, t As String
    For n = -693593 To 2958465 Step 997
        d = n + 0
        If n < 0 Then d = d - (n And 65535) / 65536 Else d = d + (n And 65535) / 65536
        t = d
        e = t
        If Abs(CDbl(e) - CDbl(d)) > 0.6 / 86400 Then bad = bad + 1
        If CStr(e) <> t Then bad = bad + 1
    Next
    Check "round trips", bad, "0"
    ' the days in order around the leap days
    For n = -693593 To 60
        If n = -690000 Then n = -110000
        If n = -108000 Then n = -500
        d = n
        t = d
        If n <> 0 Then
            If n <> 1 And last >= t Then k = k + 1
            last = t
        End If
    Next
    Check "in order", k, "0"
    ' the nearest second; the last one stays in the range
    Check "s1", CDate(1.9999999), "1900-01-01"
    Check "s2", CDate(-1.9999999), "00:00:00"
    Check "s3", CDate(-0.9999999), "1899-12-31"
    Check "s4", CDate(2958465.9999999), "9999-12-31 23:59:59"
    Check "s5", CDate(36540 + 0.4 / 86400), "2000-01-15"
    Check "s6", CDate(36540 + 0.6 / 86400), "2000-01-15 00:00:01"
End Sub

Private Function Tomorrow(ByVal D As Date) As Date
    Tomorrow = D + 1
End Function

Private Sub Later(D As Date, Optional ByVal By As Date = #12:00:00 PM#, Optional V As Variant)
    D = D + By
    If Not IsMissing(V) Then V = D
End Sub

Private Property Get Today() As Date
    Today = mD
End Property

Private Property Let Today(ByVal V As Date)
    mD = V
End Property

Private Sub Places()
    Dim d As Date, a() As Date, v As Variant, r As Rec, s As String, w(0 To 1) As Variant, x As Variant, l As Long, y As Decimal
    Static keep As Date
    Check "empty", d & mD & keep, "00:00:0000:00:0000:00:00"
    Today = "2000-01-15"
    Check "property", Today + 1, "2000-01-16"
    Check "function", Tomorrow(#2/28/2000#), "2000-02-29"
    d = #1/1/2000#
    Later d
    Check "byref", d, "2000-01-01 12:00:00"
    v = 0
    Later d, 0.25, v
    Check "byref variant", v & TypeName(v), "2000-01-01 18:00:00Date"
    v = #1/1/2000#
    Later D:=d, V:=v
    Check "byref variant 2", v, "2000-01-02 06:00:00"
    ReDim a(1 To 3)
    a(2) = d
    ReDim Preserve a(1 To 5)
    a(5) = "2001-01-01"
    Check "array", a(1) & a(2) & a(5), "00:00:002000-01-02 06:00:002001-01-01"
    v = a
    Check "array in a variant", TypeName(v) & VarType(v) & v(5), "Date()81992001-01-01"
    v(1) = "2002-02-02"
    v(2) = 5
    Check "store in it", v(1) & v(2) & a(1), "2002-02-021900-01-0400:00:00"
    s = ""
    For Each x In v
        s = s & CDbl(x) & " "
    Next
    Check "for each", s, "37289 5 0 0 36892 "
    mA(1) = #3/3/2003#
    r.D = mA(1): r.A(2) = r.D + 1
    mR = r
    Check "type", mR.D & mR.A(2) & Len(mR) & " " & LenB(mR), "2003-03-032003-03-0437 48"
    w(0) = #1/1/2000#: w(1) = w(0) + 1
    Check "variants", w(1) - w(0), "1"
    y = d
    Check "decimal", y & (y + d), "36527.2573054.5"
    l = d: Check "long", l, "36527"
    Check "str", Str(d) & Str$(#1:00:00 AM#), "2000-01-02 06:00:0001:00:00"
    Check "iif", IIf(True, d, 0) & TypeName(IIf(False, 0, d)), "2000-01-02 06:00:00Date"
    Check "text", "x" & d & "y" & Len(CStr(d)), "x2000-01-02 06:00:00y19"
    Check "like", d Like "2000-*", "True"
    If d Then Check "test", 1, "1" Else Check "test", 0, "1"
    d = 0
    If d Then Check "test 0", 1, "0" Else Check "test 0", 0, "0"
    keep = keep + 1
End Sub

Private Sub Ranges()
    Dim d As Date, v As Variant, s As String, n As Double
    On Error Resume Next
    d = 2958466: s = Err.Number: Err.Clear
    d = -693594: s = s & " " & Err.Number: Err.Clear
    d = -693593.9: s = s & " " & Err.Number & " " & d: Err.Clear
    v = 2958466: d = v: s = s & " " & Err.Number: Err.Clear
    n = 0: n = 1 / n: Err.Clear
    d = 1E+300: s = s & " " & Err.Number: Err.Clear
    d = #12/31/9999#
    d = d + 1: s = s & " " & Err.Number: Err.Clear
    d = 1 + d: s = s & " " & Err.Number: Err.Clear
    d = -d: s = s & " " & Err.Number: Err.Clear
    d = Int(CDate(-693593.5)): s = s & " " & Err.Number: Err.Clear
    d = Round(CDate(2958465.75)): s = s & " " & Err.Number: Err.Clear
    Check "ranges", s, "6 6 0 0001-01-01 21:36:00 13 6 6 6 6 6 6"
    v = #12/31/9999#
    Check "variant past the end", TypeName(v + 1) & TypeName(1 + v) & TypeName(-v), "DoubleDoubleDouble"
    v = Null
    d = v: s = Err.Number: Err.Clear
    d = CDate(v): s = s & " " & Err.Number: Err.Clear
    s = s & " " & IsNull(CVDate(v)) & " " & TypeName(CVDate("2000-01-15")) & " " & TypeName(CVDate(3))
    Check "null", s, "94 94 True Date Date"
End Sub

Private Sub Loops()
    Dim d As Date, s As String, v As Variant, n As Long
    For d = #12/30/9999# To #12/31/9999#: n = n + 1: Next
    Check "last days", n & d, "29999-12-31"
    For d = #1/1/2000# To "2000-01-03": s = s & d & " ": Next
    Check "text end", s, "2000-01-01 2000-01-02 2000-01-03 "
    n = 0
    For v = #12/30/9999# To #12/31/9999#: n = n + 1: Next
    Check "variant last days", n & TypeName(v), "2Double"
    Select Case #1/15/2000#
    Case "2000-01-15": s = "text"
    Case Else: s = "no"
    End Select
    Check "case", s, "text"
    v = #1/15/2000#
    Check "compare", (v = "2000-01-15") & (#1/15/2000# = "2000-01-15") & (#1/15/2000# = v) & (#1/15/2000# = 36540), "TrueTrueTrueTrue"
    Check "variant text", (v + "2000-01-01") - v & TypeName(v + "3") & (v + "3"), "36526Date2000-01-18"
    Check "is", IsDate(v) & IsDate(36540) & IsDate(Empty) & IsDate(Null) & IsNumeric(v) & IsDate(Nothing), "TrueFalseFalseFalseFalseFalse"
End Sub

Private Function Shift(ByVal D As Date, ByVal V As Variant) As Date
    Shift = D + V
End Function

Private Sub Threads()
    Dim t As Thread, d As Date
    d = #1/1/2000#
    Set t = CallNew Shift(d, #6:00:00 AM#)
    t.Wait
    Check "thread", t.Result & TypeName(t.Result), "2000-01-01 06:00:00Date"
End Sub

Public Sub Main(): Console.Show
    Dim i As Long, times As Long
    times = 1
    If Command$ <> "" Then times = 20000
    For i = 1 To times
        mD = 0
        Texts
        Literals
        If i = 1 Then RoundTrips
        If i = 1 Then Places
        Ranges
        Loops
        Threads
    Next
    Console.WriteLine mGood & " passed, " & mBad & " failed"
End Sub
