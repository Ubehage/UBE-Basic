Function Main() As Long
  Dim X As LongLong
  X = -9223372036854775807 - 1
  Main = Sgn(9223372036854775807) - Sgn(X)
End Function
