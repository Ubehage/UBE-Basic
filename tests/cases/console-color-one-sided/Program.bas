Function Main() As Long
  On Error Resume Next
  Console.Show
  Console.WriteText "a"
  Console.Color 14
  Console.WriteText "b"
  Console.Color , 1
  Console.WriteText "c"
  Err.Clear
  Console.Color 99
  Console.WriteLine Err.Number
  Console.ResetColor
  Console.Color , 2
  Console.WriteText "d"
  Console.Color 12, 0
  Console.Color 15
  Console.WriteText "e"
  Console.ResetColor
  Console.WriteText "f"
  Main = 1
End Function
