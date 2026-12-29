Function Main() As Long
  Dim S As String
  S = "abc"
  Mid$(S, "1") = "X"
  Main = AscW(S)
End Function
