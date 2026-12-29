Option Base 1
Function Main() As Long
  Dim A(3) As Long, M(2, 5 To 6) As Long, B(0 To 2) As Long
  Main = LBound(A) * 10000 + UBound(A) * 1000 + LBound(M) * 100 + LBound(M, 2) * 10 + LBound(B)
End Function
