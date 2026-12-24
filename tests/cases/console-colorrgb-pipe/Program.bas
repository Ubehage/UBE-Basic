Function Main() As Long
  On Error Resume Next
  Dim O As Object
  Console.Show
  Console.WriteText "a"
  Console.ColorRGB RGB(255, 128, 0), RGB(20, 20, 40)
  Console.WriteText "b"
  Console.ColorRGB QBColor(14)
  Console.ColorRGB , &HFFFFFF
  Console.WriteLine "c"
  Err.Clear
  Console.ColorRGB -1
  Console.WriteLine Err.Number
  Err.Clear
  Console.ColorRGB , &H1000000
  Console.WriteLine Err.Number
  Err.Clear
  Console.ColorRGB "x"
  Console.WriteLine Err.Number
  Err.Clear
  Console.Color Null
  Console.WriteLine Err.Number
  Err.Clear
  Console.Color 1.5, "3"
  Console.WriteLine Err.Number
  Set O = Console
  Err.Clear
  O.Color
  Console.WriteLine Err.Number
  Err.Clear
  O.ColorRGB
  Console.WriteLine Err.Number
  Err.Clear
  O.ColorRGB 5
  Console.WriteLine Err.Number
  Console.ResetColor
End Function
