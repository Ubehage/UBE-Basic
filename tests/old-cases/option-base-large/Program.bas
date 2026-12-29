Option Base 1
Function Main() As Long
  Dim A(100000) As Long
  A(100000) = 3
  Main = LBound(A) * 10 + A(100000)
End Function
