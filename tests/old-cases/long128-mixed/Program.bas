Function Main() As Long
  Dim A As Long128
  Dim L As LongLong
  Dim D As Double
  Dim C As Currency
  Dim R As Long

  On Error Resume Next
  L = 4611686018427387904
  A = L * L
  If (Err.Number = 6) Then R = (R + 1)
  Err.Clear
  A = L
  A = A * L
  If ((Err.Number = 0) And (A \ L = L)) Then R = (R + 2)
  D = A
  If ((D > 2.1E+37) And (D < 2.2E+37)) Then R = (R + 4)
  D = 1E+30
  A = D
  If ((Err.Number = 0) And (A = 1000000000000000019884624838656)) Then R = (R + 8)
  D = 1E+39
  A = D
  If (Err.Number = 6) Then R = (R + 16)
  Err.Clear
  A = 12345
  C = A + 0.5@
  If ((Err.Number = 0) And (C = 12345.5@)) Then R = (R + 32)
  A = C
  If (A = 12346) Then R = (R + 64)
  D = A / 2
  If (D = 6173) Then R = (R + 128)
  Main = R
End Function
