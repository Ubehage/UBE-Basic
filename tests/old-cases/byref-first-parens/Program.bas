Sub Two(A As Long, B As Long)
  A = A + 1
  B = B + 10
End Sub
Function Main() As Long
  Dim X As Long
  X = 1
  Dim Y As Long
  Y = 1
  Two (X), Y
  Main = X * 100 + Y
End Function
