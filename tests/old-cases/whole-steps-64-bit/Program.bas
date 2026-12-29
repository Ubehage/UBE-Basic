Function Main() As Long
  Dim A As LongLong
  Dim M As LongLong
  Dim X As LongLong
  Dim L As Long
  Dim R As Long

  On Error Resume Next
  A = 9223372036854775807
  M = -9223372036854775807 - 1
  X = (A + 1) - 1
  If (Err.Number = 6) Then R = (R + 1)
  Err.Clear
  X = (M - 1) + 1
  If (Err.Number = 6) Then R = (R + 2)
  Err.Clear
  X = (A * 2) \ 4
  If (Err.Number = 6) Then R = (R + 4)
  Err.Clear
  X = -M \ 2
  If (Err.Number = 6) Then R = (R + 8)
  Err.Clear
  X = (M \ -1) \ 2
  If (Err.Number = 6) Then R = (R + 16)
  Err.Clear
  X = M Mod -1
  If ((Err.Number = 0) And (X = 0)) Then R = (R + 32)
  Err.Clear
  L = 2147483647
  X = (L * L) \ L
  If ((Err.Number = 0) And (X = 2147483647)) Then R = (R + 64)
  Err.Clear
  X = (A - 1) + 1
  If ((Err.Number = 0) And (X = A)) Then R = (R + 128)
  Main = R
End Function
