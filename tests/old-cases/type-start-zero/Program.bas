Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  I As Integer
End Type
Function Main() As Long
  Dim X As TA
  Dim N As TN
  Main = X.B + X.L + N.A.B + N.A.L + N.I
End Function
