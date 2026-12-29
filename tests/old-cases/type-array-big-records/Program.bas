Type TA
  B As Byte
  L As Long
End Type
Type TG
  I As Integer
  A(9000) As TA
End Type
Function Main() As Long
  Dim G As TG
  G.I = 1
  G.A(0).B = 2
  G.A(9000).L = 8
  G.A(9000).B = 10
  Main = G.I + G.A(0).B + G.A(9000).L + G.A(9000).B + G.A(4500).L
End Function
