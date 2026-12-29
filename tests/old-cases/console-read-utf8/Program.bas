Function Main() As Long
  Console.Show
  Dim S As String
  Dim I As Long
  Dim T As String
  Do While Not Console.AtEnd()
    S = Console.ReadLine()
    T = ""
    For I = 1 To Len(S)
      T = T & " " & AscW(Mid$(S, I, 1))
    Next I
    Console.WriteLine Len(S) & ":" & T
  Loop
End Function
