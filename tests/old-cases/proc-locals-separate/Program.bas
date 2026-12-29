Function F() As Long
  Dim X As Long
  X = 4
  F = X
End Function
Function G() As Long
  Dim X As Long
  X = 5
  G = X
End Function
Function Main() As Long
  Dim X As Long
  X = 9
  Main = F * 10 + G
  If X <> 9 Then Main = 0
End Function
