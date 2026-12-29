Option Explicit
'MonthName and WeekdayName (VB6): the PC's language, so only what holds in any language is checked.
Dim S As String

Sub W(ByVal L As String)
  Console.WriteLine L & ": " & S & " err " & Err.Number
End Sub

Sub Main()
  Console.Show
  Dim M As Long
  Dim Ok As Boolean
  On Error Resume Next
  Ok = True
  For M = 1 To 12
    If (Len(MonthName(M)) = 0) Then Ok = False
    If (Len(MonthName(M, True)) = 0) Then Ok = False
    If (Len(MonthName(M, True)) > Len(MonthName(M))) Then Ok = False
  Next
  S = Ok: W "every month named"
  S = (MonthName(1) <> MonthName(2)): W "January is not February"
  For M = 1 To 7
    If (Len(WeekdayName(M)) = 0) Then Ok = False
    If (Len(WeekdayName(M, True)) = 0) Then Ok = False
  Next
  S = Ok: W "every day named"
  S = (WeekdayName(1, False, vbMonday) = WeekdayName(2, False, vbSunday)): W "Monday from Sunday"
  S = (WeekdayName(7, True, vbMonday) = WeekdayName(1, True, vbSunday)): W "Sunday short"
  S = (WeekdayName(3, False, vbSaturday) = WeekdayName(2, False, vbSunday)): W "Monday from Saturday"
  S = (WeekdayName(1) = WeekdayName(1, False, 0)): W "0 is the default"
  S = (WeekdayName(Weekday(Date, vbUseSystemDayOfWeek)) = WeekdayName(Weekday(Date), False, vbSunday)): W "with Weekday"
  S = "-": Err.Clear: S = MonthName(13): W "MonthName 13"
  S = "-": Err.Clear: S = MonthName(0): W "MonthName 0"
  S = "-": Err.Clear: S = WeekdayName(8): W "WeekdayName 8"
  S = "-": Err.Clear: S = WeekdayName(0): W "WeekdayName 0"
  S = "-": Err.Clear: S = WeekdayName(1, False, 8): W "WeekdayName first 8"
  S = "-": Err.Clear: S = WeekdayName(1, False, -1): W "WeekdayName first -1"
End Sub
