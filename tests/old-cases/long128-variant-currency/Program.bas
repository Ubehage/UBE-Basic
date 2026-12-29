Function Main() As Long
  Dim R As Long
  Dim V As Variant
  Dim W As Variant
  Dim A As Long128
  Dim C As Currency

  A = 12345
  V = A
  C = 1.5
  W = (V + C)
  If ((VarType(W) = vbCurrency) And (W = 12346.5)) Then R = (R + 1)
  W = (C * V)
  If ((VarType(W) = vbCurrency) And (W = 18517.5)) Then R = (R + 2)
  If ((V > C) And (C < V) And (V <> C)) Then R = (R + 4)
  A = 170141183460469231731687303715884105727
  V = A
  On Error Resume Next
  W = (V + C)
  If (Err.Number = 6) Then R = (R + 8)
  Main = R
End Function
