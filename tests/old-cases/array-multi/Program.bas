Function Main() As Long
  Dim M(1 To 2, 1 To 3) As Long
  M(2, 3) = 5
  M(1, 1) = 1
  Main = M(2, 3) * 1000 + LBound(M, 2) * 100 + UBound(M, 2) * 10 + UBound(M, 1) + M(1, 1) - 1 + M(1, 3)
End Function
