Type TA
  B As Byte
  L As Long
End Type
Sub Bump(T As TA)
  T.L = T.L + 1
End Sub
Function Main() As Long
  Dim X As TA
  X.L = 6
  Bump X
  Main = X.L
End Function
