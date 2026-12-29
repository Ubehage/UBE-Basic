Function Main() As Long
  Const K = 3
  Dim A(K, K + 1) As Long
  Main = UBound(A, 2) * 10 + UBound(A, K - 2)
End Function
