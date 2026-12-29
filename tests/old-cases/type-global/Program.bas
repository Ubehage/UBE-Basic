Global Type TG
  L As Long
End Type
Public Type TP
  L As Long
End Type
Function Main() As Long
  Dim X As TG
  Dim Y As TP
  X.L = 3
  Y.L = 4
  Main = X.L + Y.L
End Function
