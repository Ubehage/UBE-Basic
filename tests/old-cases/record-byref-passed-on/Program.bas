Type TA
  B As Byte
  L As Long
End Type
Sub Inner(T As TA)
  T.L = T.L + 1
End Sub
Sub Outer(T As TA)
  Inner T
  T.B = T.B + 1
  Inner T
End Sub
Function Main() As Long
  Dim X As TA
  Outer X
  Main = X.L + X.B
End Function
