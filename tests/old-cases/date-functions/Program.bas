Option Explicit
'The date functions of T19.7c1 (VB6, measured 2026-12-11): Year to Second and Weekday (the time rounded to whole
'seconds, halves up), DateSerial and TimeSerial (their limits and errors), CDate, DateValue, TimeValue, IsDate,
'and the number functions of a Date (Int, Fix, Abs and Round give a Date, Sgn an Integer). A Date is shown as its
'number, so the output is the same on every PC.
Dim D As Date, N As Date, S As String

Function T(ByVal X As Date) As String
  T = CStr(CDbl(X))
End Function

Sub W(ByVal L As String)
  Console.WriteLine L & ": " & S & " err " & Err.Number
  S = "-"
  Err.Clear
End Sub

Sub Main()
  Console.Show
  On Error Resume Next
  D = #12/11/2026 2:30:05 PM#
  N = -1.25
  S = "-"
  S = Year(D) & " " & Month(D) & " " & Day(D) & " " & Hour(D) & " " & Minute(D) & " " & Second(D) & " " & Weekday(D): W "parts D"
  S = Year(N) & " " & Month(N) & " " & Day(N) & " " & Hour(N) & " " & Minute(N) & " " & Second(N) & " " & Weekday(N): W "parts -1.25"
  S = Day(-657434.5) & " " & Hour(-657434.5): W "Day Hour -657434.5"
  S = Second(0.99999) & " " & Second(0.999995) & " " & Hour(0.999995) & " " & Day(0.999995): W "rounding 0.99999"
  S = Day(46367.99999999): W "Day 46367.99999999"
  S = Second(0.5 / 86400) & " " & Second(1.5 / 86400) & " " & Second(2.5 / 86400): W "Second halves"
  S = Second(2958465.9999999) & " " & Day(2958465.9999999): W "last second"
  S = Second(-1.99999999) & " " & Day(-1.99999999): W "-1.99999999"
  S = Year(46367.5) & " " & Year("2026-12-11") & " " & Year(5) & " " & Year(True) & " " & Year(1@) & " " & Year(1!): W "Year of numbers"
  S = Year(-657434.99): W "Year -657434.99"
  S = Year("abc"): W "Year abc"
  S = Weekday(D, vbMonday) & " " & Weekday(D, vbSaturday) & " " & Weekday(N) & " " & Weekday(0) & " " & Weekday(-657434): W "Weekday"
  S = Weekday(D, 8): W "Weekday 8"
  S = Weekday(D, -1): W "Weekday -1"
  S = T(DateSerial(2026, 12, 11)) & " " & T(DateSerial(2026, 13, 1)) & " " & T(DateSerial(2026, 0, 1)) & " " & T(DateSerial(2026, 1, 0)): W "DateSerial"
  S = T(DateSerial(2026, 2, 29)) & " " & T(DateSerial(2026, 1, -1)) & " " & T(DateSerial(2026, -1, 1)) & " " & T(DateSerial(2026, -13, 1)): W "DateSerial over"
  S = T(DateSerial(2026, 1, 1000)) & " " & T(DateSerial(2026, 1, 32767)) & " " & T(DateSerial(2026, 1, -32768)) & " " & T(DateSerial(2026, 100, 1)): W "DateSerial far"
  S = T(DateSerial(100, 1, 1)) & " " & T(DateSerial(9999, 12, 31)): W "DateSerial limits"
  S = T(DateSerial(100, 1, 0)): W "DateSerial 100 1 0"
  S = T(DateSerial(9999, 12, 32)): W "DateSerial 9999 12 32"
  S = T(DateSerial(10000, 1, 1)): W "DateSerial 10000"
  S = T(DateSerial(32767, 1, 1)): W "DateSerial 32767"
  S = T(DateSerial(2026, 1, 40000)): W "DateSerial day 40000"
  S = T(DateSerial(32768, 1, 1)): W "DateSerial 32768"
  S = T(DateSerial(2026.5, 1, 1)) & " " & T(DateSerial(2026, 2.5, 1)) & " " & T(DateSerial(2026, 3.5, 1)) & " " & T(DateSerial(2026, 1, 1.5)): W "DateSerial halves"
  S = T(DateSerial("2026", "12", "11")): W "DateSerial text"
  S = T(TimeSerial(14, 30, 5)) & " " & T(TimeSerial(25, 0, 0)) & " " & T(TimeSerial(24, 0, 0)) & " " & T(TimeSerial(-1, 0, 0)): W "TimeSerial"
  S = T(TimeSerial(0, -1, 0)) & " " & T(TimeSerial(0, 0, -1)) & " " & T(TimeSerial(-25, 0, 0)) & " " & T(TimeSerial(-24, 0, 0)): W "TimeSerial negative"
  S = T(TimeSerial(-48, 30, 0)) & " " & T(TimeSerial(0, 90, 0)) & " " & T(TimeSerial(0, 0, 32767)) & " " & T(TimeSerial(32767, 0, 0)): W "TimeSerial far"
  S = T(TimeSerial(2.5, 0, 0)) & " " & T(TimeSerial(0, 0, 1.5)) & " " & T(TimeSerial(1, -30, 0)) & " " & T(TimeSerial(-1, 30, 0)): W "TimeSerial mixed"
  S = T(TimeSerial(0, 0, 86400)): W "TimeSerial 86400"
  S = T(TimeSerial(0, 0, 32768)): W "TimeSerial 32768"
  S = T(CDate(46367.5)) & " " & T(CDate("2026-12-11")) & " " & T(CDate("14:30")) & " " & T(CDate(True)) & " " & T(CDate(5)) & " " & T(CDate(1@)): W "CDate"
  S = T(CDate(3000000)): W "CDate 3000000"
  S = T(CDate("abc")): W "CDate abc"
  S = T(CDate("")): W "CDate empty"
  S = T(DateValue("2026-12-11 14:30:05")) & " " & T(DateValue("14:30:05")) & " " & T(DateValue("1899-12-29 06:00")) & " " & T(DateValue(D)): W "DateValue"
  S = T(DateValue(46367.6)): W "DateValue number"
  S = T(DateValue("abc")): W "DateValue abc"
  S = T(TimeValue("2026-12-11 14:30:05")) & " " & T(TimeValue("14:30")) & " " & T(TimeValue("1899-12-29 06:00")) & " " & T(TimeValue(D)): W "TimeValue"
  S = T(TimeValue(46367.6)): W "TimeValue number"
  S = T(TimeValue("abc")): W "TimeValue abc"
  S = IsDate("2026-12-11") & " " & IsDate("abc") & " " & IsDate(5) & " " & IsDate(D) & " " & IsDate("") & " " & IsDate("2026-02-30"): W "IsDate"
  S = T(Int(D)) & " " & T(Int(N)) & " " & T(Fix(N)) & " " & T(Abs(N)) & " " & Sgn(D) & " " & Sgn(N) & " " & T(Round(D)) & " " & T(Round(D, 2)): W "number functions"
  S = T(Int(-0.5 + D - D)): W "Int -0.5 Double"
  S = CDbl(D) & " " & CSng(D) & " " & CLng(D) & " " & CCur(D) & " " & Len(D): W "conversions"
  S = CInt(D): W "CInt D"
End Sub
