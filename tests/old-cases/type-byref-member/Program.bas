Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Sub BumpLong(L As Long)
  L = L + 100
End Sub
Sub BumpByte(ByRef B As Byte)
  B = B + 1
End Sub
Function Main() As Long
  Dim X As TA
  Dim N As TN
  X.L = 7
  BumpLong X.L
  Call BumpLong(N.A.L)
  BumpByte N.B
  BumpByte N.A.B
  Main = X.L + N.A.L - N.B - N.A.B + 2
End Function
