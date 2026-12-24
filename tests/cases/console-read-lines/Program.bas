Function Main() As Long
  On Error Resume Next
  Console.Show
  Dim S As String
  Dim N As Long
  Do While Not Console.AtEnd()
    S = Console.ReadLine()
    N = N + 1
    Console.WriteLine N & ":" & S & ":" & Len(S)
  Loop
  S = "kept"
  Err.Clear
  S = Console.ReadLine()
  Console.WriteLine Err.Number & " " & S
  If Console.AtEnd() Then Main = N
End Function
