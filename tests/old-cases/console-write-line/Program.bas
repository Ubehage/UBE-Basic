Function Main() As Long
  Console.Show
  Dim S As String
  Dim L As Long
  Console.WriteLine "Hello"
  Console.WriteText "a"
  Console.WriteText "b"
  Console.WriteLine ""
  Console.WriteLine "without the prefix"
  L = -45
  Console.WriteLine L
  Console.WriteLine L * 2 + 1
  Console.WriteText True
  Console.WriteLine (1 = 2)
  S = "joined"
  Console.WriteLine S & " " & L
  Console.WriteText ""
  Console.WriteLine 9223372036854775807
  Main = 3
End Function
