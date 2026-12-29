Function Fact(ByVal N As Long) As Long
  If N > 1 Then GoTo More
  Fact = 1
  Exit Function
More:
  Fact = N * Fact(N - 1)
End Function
Function Main() As Long
  Main = Fact(5)
End Function
