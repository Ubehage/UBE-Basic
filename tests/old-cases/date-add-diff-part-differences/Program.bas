Option Explicit
'Where DateAdd, DateDiff and DatePart differ from VB6 on purpose (2026-12-11). The number of intervals is a
'LongLong (VB6: a Long, error 6 beyond it). DateDiff counts hours, minutes and seconds on the line of time
'(the owner corrected VB6, which is one off across 1899-12-30 and for a negative time on that day). DatePart
'with vbFirstFourDays gives week 1 to the days of the next year's week 1 (the owner corrected VB6's 53).
Dim D As Date, S As String

Function T(ByVal X As Date) As String
  T = CStr(CDbl(X))
End Function

Sub W(ByVal L As String)
  Console.WriteLine L & ": " & S & " err " & Err.Number
End Sub

Sub Main()
  Console.Show
  On Error Resume Next
  D = #12/11/2026 2:30:05 PM#
  S = "-": Err.Clear: S = T(DateAdd("s", 3000000000#, D)): W "DateAdd s 3e9 (VB6 error 6)"
  S = "-": Err.Clear: S = T(DateAdd("s", 1E+10, D)): W "DateAdd s 1e10 (VB6 error 6)"
  S = "-": Err.Clear: S = T(DateAdd("d", 1E+10, D)): W "DateAdd d 1e10 (VB6 error 6)"
  S = "-": Err.Clear: S = T(DateAdd("s", 1E+19, D)): W "DateAdd s 1e19"
  S = "-": Err.Clear: S = T(DateAdd("s", -1E+19, D)): W "DateAdd s -1e19"
  S = "-": Err.Clear: S = DateDiff("n", -0.5, 0.5): W "DateDiff n -0.5 0.5 (VB6 1)"
  S = "-": Err.Clear: S = DateDiff("h", -1.75, 0.25): W "DateDiff h across 0"
  S = "-": Err.Clear: S = DateDiff("s", -1.5 / 86400, 0): W "DateDiff s negative time"
  S = "-": Err.Clear: S = DateDiff("h", 0.25, -1.75): W "DateDiff h across 0 back"
  S = "-": Err.Clear: S = DateDiff("ww", D, D, 1, 4): W "DateDiff week rule 4"
  S = "-": Err.Clear: S = DatePart("ww", #12/29/2003#, vbMonday, vbFirstFourDays): W "DatePart ww 2003-12-29 (VB6 53)"
  S = "-": Err.Clear: S = DatePart("ww", #12/31/2007#, vbMonday, vbFirstFourDays): W "DatePart ww 2007-12-31 (VB6 53)"
  S = "-": Err.Clear: S = DatePart("ww", #12/28/2003#, vbMonday, vbFirstFourDays): W "DatePart ww 2003-12-28"
  S = "-": Err.Clear: S = DatePart("ww", #1/1/2027#, vbMonday, vbFirstFourDays): W "DatePart ww 2027-01-01"
  S = "-": Err.Clear: S = DatePart("ww", #12/31/9999#, vbMonday, vbFirstFourDays): W "DatePart ww 9999-12-31"
  S = "-": Err.Clear: S = DatePart("ww", #1/1/100#, vbMonday, vbFirstFourDays): W "DatePart ww 0100-01-01"
  S = "-": Err.Clear: S = DatePart("ww", #1/1/100#, vbSunday, vbFirstFullWeek): W "DatePart ww 0100-01-01 full"
End Sub
