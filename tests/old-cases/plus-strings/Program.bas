Function Main() As Long
  Dim S As String
  S = "A"
  S = S + "B"
  If S = "AB" And Len("a" + "b") = 2 Then Main = 1
End Function
