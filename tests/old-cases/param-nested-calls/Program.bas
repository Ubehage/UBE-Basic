Function Sum3(ByVal A As Long, ByVal B As Long, ByVal C As Long) As Long
  Sum3 = A * 100 + B * 10 + C
End Function
Function Main() As Long
  Main = Sum3(Sum3(0, 0, 3), Sum3(0, 0, 2), Sum3(0, 0, 1))
End Function
