Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  Dim Y As TA
  X.L = 5
  Y = X
  X.L = 6
  Main = Y.L * 10 + X.L
End Function
