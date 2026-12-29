Function Main() As Long
  Dim A(10) As Long, I As Long
  A(3) = 7
  I = 1
  A(A(3) + I * 2) = 4
  Main = A(9) + A((I + 2))
End Function
