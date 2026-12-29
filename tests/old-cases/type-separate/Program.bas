Type TA
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  Dim Y As TA
  X.L = 1
  Y.L = 20
  Main = X.L + Y.L
End Function
