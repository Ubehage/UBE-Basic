Function Main() As Long
  Dim A As Long128
  Dim B As Long128
  Dim R As Long

  On Error Resume Next
  A = -170141183460469231731687303715884105727
  If (Abs(A) = 170141183460469231731687303715884105727) Then R = (R + 1)
  A = (A - 1)
  B = 5
  B = Abs(A)
  If ((Err.Number = 6) And (B = 5)) Then R = (R + 2)
  Err.Clear
  If ((Sgn(A) = -1) And (Sgn(A - A) = 0) And (Sgn(18446744073709551616) = 1)) Then R = (R + 4)
  If ((Int(A) = A) And (Fix(A) = A)) Then R = (R + 8)
  If (Round(A) = A) Then R = (R + 16)
  B = Round(A, 23)
  If (Err.Number = 5) Then R = (R + 32)
  Err.Clear
  Main = R
End Function
