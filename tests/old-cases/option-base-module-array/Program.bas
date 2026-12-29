Option Base 1
Dim G(2) As Long
Function Main() As Long
  G(1) = 4
  Main = LBound(G) * 100 + UBound(G) * 10 + G(1)
End Function
