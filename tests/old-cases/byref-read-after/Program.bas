Function Bump(V As Long) As Long
  V = V * 10
  Bump = 1
End Function
Function Main() As Long
  Dim X As Long
  X = 1
  X = 5
  X = Bump(X) + X
  Main = X
End Function
