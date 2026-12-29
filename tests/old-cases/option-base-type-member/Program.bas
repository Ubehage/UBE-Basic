Option Base 1
Type TV
  V(3) As Long
End Type
Function Main() As Long
  Dim R(2) As TV
  Dim X As TV
  Main = LBound(R) * 1000 + LBound(X.V) * 100 + UBound(X.V) * 10 + Len(X) \ 4
End Function
