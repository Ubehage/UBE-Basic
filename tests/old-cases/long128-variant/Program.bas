Function Main() As Long
  Dim V As Variant
  Dim W As Variant
  Dim A As Long128
  Dim L As LongLong
  Dim D As Double
  Dim R As Long

  On Error Resume Next
  A = 170141183460469231731687303715884105727
  V = A
  If ((VarType(V) = 128) And (vbLong128 = 128)) Then R = (R + 1)
  If (TypeName(V) = "Long128") Then R = (R + 2)
  If (CStr(V) = "170141183460469231731687303715884105727") Then R = (R + 4)
  W = V
  V = 1
  If (W = A) Then R = (R + 8)
  A = 0
  A = W
  If (A = 170141183460469231731687303715884105727) Then R = (R + 16)
  V = (W + 1)
  If (VarType(V) = vbDouble) Then R = (R + 32)
  V = ((W - W) + 5)
  If ((VarType(V) = vbLong128) And (V = 5)) Then R = (R + 64)
  V = (W \ 1000000000000000000000)
  If ((V = 170141183460469231) And (VarType(V) = vbLong128)) Then R = (R + 128)
  L = W
  If (Err.Number = 6) Then R = (R + 256)
  Err.Clear
  V = Abs(-W)
  If ((V = W) And (VarType(V) = vbLong128)) Then R = (R + 512)
  V = (W And 255)
  If ((V = 255) And (VarType(V) = vbLong128)) Then R = (R + 1024)
  V = ("x" & W)
  If (V = "x170141183460469231731687303715884105727") Then R = (R + 2048)
  D = W
  If ((D > 1.7E+38) And (D < 1.71E+38)) Then R = (R + 4096)
  V = 18446744073709551616
  If ((VarType(V) = vbLong128) And (V > W - W) And (V < W) And (V > 1E+19)) Then R = (R + 8192)
  V = "18446744073709551616"
  A = V
  If (A = 18446744073709551616) Then R = (R + 16384)
  Main = R
End Function
