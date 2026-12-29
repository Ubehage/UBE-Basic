Function Main() As Long
  Dim A(10) As Long
  Dim B() As Long
  Dim M(2, 4) As Long
  Dim V As Variant
  Dim N As Long128
  Dim R As Long

  On Error Resume Next
  N = 3
  A(N) = 7
  If ((A(N) + A(3)) = 14) Then R = (R + 1)
  ReDim B(5)
  B(N) = 9
  If ((B(N) + B(3)) = 18) Then R = (R + 2)
  If (UBound(M, N - 1) = 4) Then R = (R + 4)
  V = Array(10, 20, 30, 40)
  If (V(N) = 40) Then R = (R + 8)
  N = 1180591620717411303424
  A(N) = 1
  If (Err.Number = 9) Then R = (R + 16)
  Err.Clear
  B(N) = 1
  If (Err.Number = 9) Then R = (R + 32)
  Err.Clear
  V(N) = 1
  If (Err.Number = 9) Then R = (R + 64)
  Main = R
End Function
