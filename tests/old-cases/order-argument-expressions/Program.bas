Function Bump(V As Long) As Long
  V = V * 10
  Bump = 1
End Function
Function Same(ByVal V As Long) As Long
  Same = V
End Function
Function Sum3(ByVal A As Long, ByVal B As Long, ByVal C As Long) As Long
  Sum3 = A * 10000 + B * 100 + C
End Function
Function Main() As Long
  Dim X As Long
  X = 1
  Main = Sum3(X + Same(X), Bump(X), 0)
End Function
