Function Main() As Long
  Console.Show
  Dim S As String
  S = String$(4095, "a") & ChrW$(&HD83D) & ChrW$(&HDE00) & String$(8190, "b") & ChrW$(233) & String$(20000, "c")
  Console.WriteText S
  Console.WriteLine ""
  Main = Len(S)
End Function
