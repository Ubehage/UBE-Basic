Sub Bump(X As Long)
  X = X + 1
End Sub
Function Main() As Long
  Dim A(3) As Long
  Bump A(2)
  Bump A(2)
  Main = A(2)
End Function
