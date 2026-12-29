Function Main() As Long
  Dim S As String
  S = "abc"
  Mid(S, "1", 1) = "x"
  Main = AscW(S)
End Function
