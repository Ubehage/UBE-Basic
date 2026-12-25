' Year, Month, Day, Hour, Minute, Second, Weekday and StrConv given a Variant (0.0.109), as VB6 (measured
' 2026-12-12): Null gives Null; a Date, a number or Empty gives the Integer part (StrConv a String); storing
' a Null result into an Integer is error 94. Err is kept.
Option Explicit
Private Sub Report(ByVal Title As String, ByVal V As Variant)
  If IsNull(V) Then
    Console.WriteLine Title & ": err=" & Err.Number & " VarType=" & VarType(V) & " [Null]"
  Else
    Console.WriteLine Title & ": err=" & Err.Number & " VarType=" & VarType(V) & " [" & V & "]"
  End If
  Err.Clear
End Sub

Sub Main()
  Console.Show
  Dim V As Variant, N As Integer
  On Error Resume Next
  V = Null
  Report "Year Null", Year(V)
  Report "Month Null", Month(V)
  Report "Day Null", Day(V)
  Report "Hour Null", Hour(V)
  Report "Minute Null", Minute(V)
  Report "Second Null", Second(V)
  Report "Weekday Null", Weekday(V)
  Report "Weekday Null 2", Weekday(V, vbMonday)
  Report "StrConv Null", StrConv(V, vbFromUnicode)
  V = DateSerial(2001, 2, 3) + TimeSerial(4, 5, 6)
  Report "Year", Year(V)
  Report "Month", Month(V)
  Report "Day", Day(V)
  Report "Hour", Hour(V)
  Report "Minute", Minute(V)
  Report "Second", Second(V)
  Report "Weekday", Weekday(V)
  Report "Weekday Monday", Weekday(V, vbMonday)
  V = 36926.5
  Report "Day of a number", Day(V)
  Report "Hour of a number", Hour(V)
  V = Empty
  Report "Day Empty", Day(V)
  V = "abcd"
  Report "StrConv", Len(StrConv(V, vbFromUnicode))
  Report "StrConv back", StrConv(StrConv(V, vbFromUnicode), vbUnicode)
  V = Null: N = 7: N = Day(V)
  Report "Null into an Integer", N
  V = DateSerial(2001, 2, 3): Err.Number = 11: N = Day(V)
  Report "Err kept", N
End Sub
