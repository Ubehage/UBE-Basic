Function Main() As Long
  Dim S As String
  S = "abc"
  Mid$(S, 1, 1) = 5
  If S = "5bc" Then Main = 7
End Function
