Function Main() As Long
  Console.Show
  Console.WriteLine "Hello"
  Console.WriteText "a"
  Console.WriteText "b"
  Console.WriteLine ""
  Console.WriteLine -45
  Console.WriteLine "caf" & ChrW$(233) & " " & ChrW$(&H20AC)
  Console.WriteLine String$(9000, "x")
  Console.WriteText "end"
  Main = 4
End Function
