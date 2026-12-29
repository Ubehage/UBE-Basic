Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  Dim X As TA
  Main = VarPtr(X.L) - VarPtr(X)
  If VarPtr(X) <> VarPtr(X.B) Then Main = 100
End Function
