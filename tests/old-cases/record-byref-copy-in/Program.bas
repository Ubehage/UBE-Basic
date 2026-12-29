Type TA
  B As Byte
  L As Long
End Type
Sub Twice(T As TA)
  Dim Copy As TA
  Copy = T
  Copy.L = Copy.L * 2
  T = Copy
End Sub
Function Main() As Long
  Dim X As TA
  X.L = 6
  Twice X
  Main = X.L
End Function
