Function Main() As Long
  Dim S As String
  Dim T As String
  S = "ab"
  T = S
  T = "xyz"
  Main = Len(S) * 10 + Len(T)
End Function
