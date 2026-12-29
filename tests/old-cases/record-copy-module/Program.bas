Type TA
  B As Byte
  L As Long
End Type
Dim G As TA
Function Main() As Long
  Dim X As TA
  X.L = 5
  G = X
  G.L = G.L + 1
  X = G
  Main = X.L + G.L - 1
End Function
