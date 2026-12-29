Function Main() As Long
  On Error Resume Next
  Console.Show
  Console.WriteText "a"
  Console.Color 14, 1
  Console.WriteText "b"
  Console.Color 15, 0
  Console.WriteLine "c"
  Console.ResetColor
  Console.WriteLine "d"
  Console.Color 3, 2
  Err.Clear
  Console.Color 16, 0
  Console.WriteLine Err.Number
  Err.Clear
  Console.Color 1, -1
  Console.WriteLine Err.Number
  Console.Color 0, 15
  Console.WriteText "e"
  Console.ResetColor
  Console.WriteText "f"
  Main = 1
End Function
