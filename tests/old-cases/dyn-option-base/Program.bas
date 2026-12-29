Option Base 1

Function Main() As Long
  Dim A() As Long
  ReDim A(3)
  Main = LBound(A) * 10 + UBound(A)
End Function
