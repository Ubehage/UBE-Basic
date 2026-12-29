Function Main() As Long
  Dim A(100000000) As Long
  A(5) = 1
  A(100000000) = 2
  Main = A(5) * 10 + A(100000000) + A(7)
End Function
