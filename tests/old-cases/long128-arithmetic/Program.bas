Function Main() As Long
  Dim A As Long128
  Dim B As Long128
  Dim L As LongLong
  Dim R As Long

  On Error Resume Next
  L = 9223372036854775807
  A = L
  A = A * 4
  B = A \ 4
  If (B = L) Then R = (R + 1)
  A = (A + 1) - 1
  If (A > L) Then R = (R + 2)
  L = B
  If ((Err.Number = 0) And (L = 9223372036854775807)) Then R = (R + 4)
  L = A
  If (Err.Number = 6) Then R = (R + 8)
  Err.Clear
  A = 170141183460469231731687303715884105727
  A = A + 1
  If (Err.Number = 6) Then R = (R + 16)
  Err.Clear
  B = -A - 1
  If ((Err.Number = 0) And (B < 0) And ((B + A) = -1)) Then R = (R + 32)
  B = -B
  If (Err.Number = 6) Then R = (R + 64)
  Err.Clear
  A = (A \ 1000000000000000000) * 1000000000000000000
  If (A = 170141183460469231731000000000000000000) Then R = (R + 128)
  A = (Not A) And 255
  If (A = 255) Then R = (R + 256)
  Main = R
End Function
