Sub Two(A As Long, B As Long)
  A = A + 1
  B = B + 10
End Sub
Function Main() As Long
  Dim X As Long
  X = 1
  Two X, X
  Main = X
End Function
