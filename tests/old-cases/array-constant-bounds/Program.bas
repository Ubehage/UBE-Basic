Const K = 4
Function Main() As Long
  Dim D(K * 2 + 1) As Long, E(-K To K) As Byte
  Main = UBound(D) * 10 + UBound(E) + LBound(E)
End Function
