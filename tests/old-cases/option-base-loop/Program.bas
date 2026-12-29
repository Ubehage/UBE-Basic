Option Base 1
Function Main() As Long
  Dim A(3) As Long
  Dim I As Long, S As Long
  For I = LBound(A) To UBound(A)
    A(I) = I
  Next I
  For I = 1 To 3
    S = S * 10 + A(I)
  Next I
  Main = S
End Function
