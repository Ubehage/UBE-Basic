Function Main() As Long
  Dim X As Long
  Dim A(100000) As Long
  Dim S(10) As Long
  Dim B(200000) As Integer
  X = 1
  A(100000) = 2
  S(10) = 3
  B(200000) = 4
  B(0) = 5
  Main = X * 10000 + A(100000) * 1000 + S(10) * 100 + B(200000) * 10 + B(0) + A(0)
End Function
