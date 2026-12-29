Function Main() As Long
  Console.Show
  Dim S As String
  S = Console.ReadLine()
  Console.WriteLine Len(S) & " " & AscW(Mid$(S, 2, 1))
  S = Console.ReadLine()
  Console.WriteLine Len(S) & " " & AscW(Right$(S, 1))
  S = Console.ReadLine()
  Console.WriteLine Len(S)
End Function
