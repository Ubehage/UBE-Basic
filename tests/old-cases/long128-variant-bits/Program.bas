Function Main() As Long
  Dim R As Long

  If Same(-1) Then R = (R + 1)
  If Same(18446744073709551615) Then R = (R + 2)
  If Same(18446744073709551616) Then R = (R + 4)
  If Same(9223372036854775808) Then R = (R + 8)
  If Same(-9223372036854775809) Then R = (R + 16)
  If Same(-9223372036854775808) Then R = (R + 32)
  If Same(-170141183460469231731687303715884105727) Then R = (R + 64)
  Main = R
End Function

Function Same(ByVal A As Long128) As Boolean
  Dim V As Variant
  Dim B As Long128

  V = A
  B = V
  If (B <> A) Then Exit Function
  If (VarType(V) <> vbLong128) Then Exit Function
  If (CStr(V) <> CStr(A)) Then Exit Function
  If (CDbl(V) <> CDbl(A)) Then Exit Function
  If ((V + 0) <> A) Then Exit Function
  If ((V - A) <> 0) Then Exit Function
  Same = True
End Function
