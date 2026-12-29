Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Sub Bump(ByRef T As TA)
  T.L = T.L + 1
End Sub
Function Main() As Long
  Dim N As TN
  N.A.L = 100
  Call Bump(N.A)
  Main = N.A.L
End Function
