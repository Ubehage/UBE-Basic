Sub Bump(X As Long)
  X = X + 1
End Sub
Function Main() As Long
  Dim A(100000) As Long
  Bump A(99999)
  Bump A(99999)
  Main = A(99999)
End Function
