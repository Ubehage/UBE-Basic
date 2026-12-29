Private Type TP
  L As Long
End Type
Public Sub S(X As TP)
  X.L = 1
End Sub
Function Main() As Long
  Dim X As TP
  S X
  Main = X.L
End Function
