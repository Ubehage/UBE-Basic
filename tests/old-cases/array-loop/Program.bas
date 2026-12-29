Function Main() As Long
  Dim A(1 To 10) As Long, I As Long, S As Long
  For I = 1 To 10
    A(I) = I * I
  Next I
  For I = LBound(A) To UBound(A)
    S = S + A(I)
  Next I
  Main = S
End Function
