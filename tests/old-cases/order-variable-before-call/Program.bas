Function Bump(V As Long) As Long
  V = V * 10
  Bump = 1
End Function
Function Main() As Long
  Dim X As Long
  X = 5
  Main = X * 2 + Bump(X)
End Function
