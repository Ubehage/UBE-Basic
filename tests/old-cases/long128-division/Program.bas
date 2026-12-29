Function Main() As Long
  Dim A As Long128
  Dim B As Long128
  Dim R As Long

  On Error Resume Next
  A = -170141183460469231731687303715884105727 - 1
  B = A \ -1
  If (Err.Number = 6) Then R = (R + 1)
  Err.Clear
  B = A Mod -1
  If ((Err.Number = 0) And (B = 0)) Then R = (R + 2)
  B = A \ 0
  If (Err.Number = 11) Then R = (R + 4)
  Err.Clear
  B = (A + 7) \ 1000
  If (B = -170141183460469231731687303715884105) Then R = (R + 8)
  B = (A + 7) Mod 1000
  If (B = -721) Then R = (R + 16)
  B = 170141183460469231731687303715884105727 \ 9223372036854775808
  If (B = 18446744073709551615) Then R = (R + 32)
  B = 170141183460469231731687303715884105727 Mod 9223372036854775808
  If (B = 9223372036854775807) Then R = (R + 64)
  Main = R
End Function
