Function Main() As Long
  Dim A As Long128
  Dim B As Long128
  Dim D As Double
  Dim S As Single
  Dim R As Long

  On Error Resume Next
  A = 1267650600228229401496703205376
  D = A
  B = D
  If (B = A) Then R = (R + 1)
  D = (A + 1)
  B = D
  If (B = A) Then R = (R + 2)
  D = 18446744073709553664
  B = D
  If (B = 18446744073709551616) Then R = (R + 4)
  D = 18446744073709557760
  B = D
  If (B = 18446744073709559808) Then R = (R + 8)
  D = 18446744073709553665
  B = D
  If (B = 18446744073709555712) Then R = (R + 16)
  A = -1267650600228229401496703205376
  D = A
  B = D
  If ((B = A) And (D < -1E+30)) Then R = (R + 32)
  D = 1E+39
  B = 5
  B = D
  If ((Err.Number = 6) And (B = 5)) Then R = (R + 64)
  Err.Clear
  A = -170141183460469231731687303715884105727 - 1
  D = A
  B = D
  If ((B = A) And (Err.Number = 0)) Then R = (R + 128)
  D = -D
  B = D
  If (Err.Number = 6) Then R = (R + 256)
  Err.Clear
  A = 1267650600228229401496703205376
  S = A
  B = S
  If (B = A) Then R = (R + 512)
  A = 12345
  B = A / 2
  If (B = 6172) Then R = (R + 1024)
  Main = R
End Function
