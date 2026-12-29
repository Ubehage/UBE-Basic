Type TG
  V(20000) As Long
End Type
Function Main() As Long
  Dim G As TG
  G.V(0) = 5
  G.V(20000) = 7
  Main = G.V(0) + G.V(20000) + G.V(10000)
End Function
