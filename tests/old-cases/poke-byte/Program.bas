Function Main() As Long
  Dim L As Long
  PokeByte VarPtr(L) + 1, 2
  Main = L
End Function
