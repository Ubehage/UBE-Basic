Type TA
  B As Byte
  L As Long
End Type
Function Make() As TA
  Dim X As TA
  X.L = 20
  X.B = 1
  Make = X
End Function
Function Main() As Long
  Dim Y As TA
  Y = Make()
  Main = Y.L + Y.B
End Function
