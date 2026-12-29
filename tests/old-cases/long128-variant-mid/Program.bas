Function Main() As Long
  Dim R As Long
  Dim V As Variant
  Dim A As Long128

  A = 18446744073709551616
  V = A
  Mid(V, 1, 1) = "9"
  If ((V = "98446744073709551616") And (VarType(V) = vbString)) Then R = (R + 1)
  A = 170141183460469231731687303715884105727
  V = A
  Change V
  If (V = "x70141183460469231731687303715884105727") Then R = (R + 2)
  V = A
  Mid(V, 2) = "0"
  V = A
  If ((V = A) And (VarType(V) = vbLong128)) Then R = (R + 4)
  Main = R
End Function

Sub Change(V As Variant)
  Mid(V, 1, 1) = "x"
End Sub
