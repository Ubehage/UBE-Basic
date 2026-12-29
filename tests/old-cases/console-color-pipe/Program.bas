Function Main() As Long
  On Error Resume Next
  Console.Show
  Console.WriteText "a"
  Console.Color 14, 1
  Console.WriteLine "b"
  Console.ResetColor
  Console.Color 99, 0
  Console.WriteLine Err.Number
  Console.ResetColor
End Function
