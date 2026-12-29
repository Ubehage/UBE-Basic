Sub Inc(V As Long)
  V = V + 1
End Sub
Function Main() As Long
  Dim X As Long
  X = 1
  Call Inc((X))
  Main = X
End Function
