Function Main() As Long
  On Error Resume Next
  Console.Show
  Dim S As String
  S = "kept"
  S = Console.ReadLine()
  If Err.Number = 62 And S = "kept" And Console.AtEnd() Then Main = 1
End Function
