Function Main() As Long
  Dim A(10) As Long, B(1 To 5) As Long, C(-3 To 3) As Integer
  Main = UBound(A) * 1000 + UBound(B) * 100 + (LBound(C) + 3) * 10 + LBound(B) + LBound(A) + UBound(C) - 3
End Function
