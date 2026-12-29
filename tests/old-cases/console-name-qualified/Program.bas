Option Explicit
Function Main() As Long
  Console.Show
  Console.WriteText "a"
  Console.WriteLine "b"
  console.writeline "c"
  If Console.AtEnd Then Main = 3
End Function
