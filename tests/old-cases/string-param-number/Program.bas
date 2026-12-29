Function P(ByVal X As String) As Long
  P = AscW(X)
End Function

Function Main() As Long
  Main = P(5 + 1)
End Function
