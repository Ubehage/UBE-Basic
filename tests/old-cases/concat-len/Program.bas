Function Main() As Long
  Dim S As String
  S = "c"
  Main = Len("ab" & S) * 10 + LenB("ab" & S)
End Function
