Function Total(A() As Long) As Long
  Total = A(1) + A(3)
End Function

Function Main() As Long
  Dim K(1 To 3) As Long
  Dim D() As Long
  Dim I As Long
  Dim S As Long
  ReDim D(1 To 3)
  K(1) = 1
  K(3) = 2
  D(1) = 3
  D(3) = 4
  For I = 1 To 1000000
    S = S + Total(K) + Total(D)
  Next I
  Main = S \ 1000
End Function