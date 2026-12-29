Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  X.L = 7
  X = X
  Main = X.L
End Function
