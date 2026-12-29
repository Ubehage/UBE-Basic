Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Function Main() As Long
  Dim X As TA
  Dim N As TN
  Dim M As TN
  X.B = 2
  X.L = 30
  N.A = X
  N.B = 4
  M = N
  X = M.A
  N.A.L = 99
  Main = X.L * 7 + X.B + M.B + M.A.L - 30 - 2
End Function
