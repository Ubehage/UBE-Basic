Option Explicit
Sub Main()
  Console.Show
  Console.WriteLine "Year " & VarType(Year(Null)) & " " & IsNull(Year(Null))
  Console.WriteLine "Month " & VarType(Month(Null))
  Console.WriteLine "Day " & VarType(Day(Null))
  Console.WriteLine "Hour " & VarType(Hour(Null))
  Console.WriteLine "Minute " & VarType(Minute(Null))
  Console.WriteLine "Second " & VarType(Second(Null))
  Console.WriteLine "Weekday " & VarType(Weekday(Null))
  Console.WriteLine "end"
End Sub
