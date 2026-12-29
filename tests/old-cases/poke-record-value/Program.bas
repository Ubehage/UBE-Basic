Type TA
  B As Byte
  L As Long
End Type
Sub Main()
  Dim X As TA, L As Long
  PokeLong VarPtr(L), X
End Sub
