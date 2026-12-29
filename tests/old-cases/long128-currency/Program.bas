Function Main() As Long
  Dim A As Long128
  Dim C As Currency
  Dim R As Long
  A = 123456789012345
  C = A
  If (C = 123456789012345@) Then R = (R + 1)
  C = 12.5
  A = C
  If (A = 12) Then R = (R + 2)
  A = (A + C)
  If (A = 24) Then R = (R + 4)
  A = 170141183460469231731687303715884105727
  On Error Resume Next
  C = A
  If (Err.Number = 6) Then R = (R + 8)
  Main = R
End Function
