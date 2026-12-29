Type TA
  B As Byte
  L As Long
End Type
Type TN
  A As TA
  B As Byte
End Type
Sub Main()
  Dim N As TN
  Dim L As Long
  L = N.B
  L = N.A.L
  L = N.A
End Sub
