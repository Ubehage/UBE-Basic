Function Main() As Long
  Dim A(16383) As Long
  Dim B(16384) As Long
  A(16383) = 1
  B(16384) = 2
  Main = A(16383) * 10 + B(16384) + UBound(B) - UBound(A)
End Function
