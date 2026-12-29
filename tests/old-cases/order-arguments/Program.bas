Function Bump(V As Long) As Long
  V = V * 10
  Bump = 1
End Function
Function Sum(ByVal A As Long, ByVal B As Long) As Long
  Sum = A * 1000 + B
End Function
Function Main() As Long
  Dim X As Long
  X = 5
  Main = Sum(X, Bump(X))
End Function
