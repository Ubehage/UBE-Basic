Sub Inc(V As Long)
  V = V + 1
End Sub
Sub PassOn(ByVal V As Long)
  Inc V
End Sub
Function Main() As Long
  Dim X As Long
  X = 1
  PassOn X
  Main = X
End Function
