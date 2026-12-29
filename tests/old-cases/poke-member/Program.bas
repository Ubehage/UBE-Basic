Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  PokeLong VarPtr(X.L), 9
  PokeByte VarPtr(X), 4
  Main = X.L * 10 + X.B
End Function
