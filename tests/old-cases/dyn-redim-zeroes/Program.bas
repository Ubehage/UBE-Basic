Function Main() As Long
  Dim A() As Long
  ReDim A(2)
  A(1) = 7
  ReDim A(2)
  Main = A(1) + 1
End Function
