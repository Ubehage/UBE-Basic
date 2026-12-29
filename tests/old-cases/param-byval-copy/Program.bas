Sub Change(ByVal V As Long)
  V = 99
End Sub
Function Main() As Long
  Dim X As Long
  X = 1
  Change X
  Main = X
End Function
