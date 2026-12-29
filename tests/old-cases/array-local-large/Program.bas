Function Main() As Long
  Dim A(100000) As Long
  A(100000) = 5
  A(0) = 2
  Main = A(100000) + A(0) + A(50000)
End Function
