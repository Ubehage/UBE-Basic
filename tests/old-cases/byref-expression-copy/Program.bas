Sub Inc(V As Long)
  V = V + 1
End Sub
Function Main() As Long
  Dim X As Long
  X = 1
  Inc X + 0
  Main = X
End Function
