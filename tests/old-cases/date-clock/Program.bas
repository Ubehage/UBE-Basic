Option Explicit
'Now, Date, Time, Timer, Date$ and Time$ (VB6): the PC's clock, so only what holds at any time is checked;
'a run across midnight could fail once.

Sub Main()
  Console.Show
  Dim D As Date
  Dim T As Date
  Dim S As Single
  Dim Text As String
  D = Now
  T = Time
  S = Timer
  Console.WriteLine "Date is Now's day: " & (Date = Int(D))
  Console.WriteLine "Now has no time over a day: " & ((D - Date) >= 0) & " " & ((D - Date) < 1)
  Console.WriteLine "Time on 1899-12-30: " & (T >= 0) & " " & (T < 1)
  Console.WriteLine "Time is Now's time: " & (Abs(T - (D - Date)) < (2 / 86400))
  Console.WriteLine "Timer is Time in seconds: " & (Abs(S - (T * 86400)) < 2)
  Console.WriteLine "whole seconds: " & (Second(D) = ((D - Date) * 86400) Mod 60)
  Console.WriteLine "a year: " & ((Year(Now) >= 2026) And (Year(Now) <= 9999))
  Text = Date$
  Console.WriteLine "Date$ mm-dd-yyyy: " & (Text = Right$("0" & Month(Date), 2) & "-" & Right$("0" & Day(Date), 2) & "-" & Year(Date))
  Text = Time$
  Console.WriteLine "Time$ hh:mm:ss: " & (Len(Text) = 8) & " " & (Mid$(Text, 3, 1) = ":") & " " & (Mid$(Text, 6, 1) = ":") & " " & (Abs(TimeSerial(Val(Left$(Text, 2)), Val(Mid$(Text, 4, 2)), Val(Right$(Text, 2))) - Time) < (2 / 86400))
  Console.WriteLine "Date in arithmetic: " & ((Date + 1) - Date) & " " & (DateDiff("d", Date, Now) = 0)
End Sub
