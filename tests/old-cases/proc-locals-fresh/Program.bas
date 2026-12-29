Function F() As Long
  Dim X As Long
  X = X + 1
  F = X
End Function
Function Main() As Long
  Main = F + F
End Function
