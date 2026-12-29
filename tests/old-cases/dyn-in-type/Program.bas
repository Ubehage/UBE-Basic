Type TV
  V() As Long
End Type

Function Main() As Long
  Dim T As TV
  ReDim T.V(1 To 2)
  T.V(2) = 5
  Main = T.V(2) + Len(T)
End Function
