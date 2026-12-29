Function Main() As Long
  Dim L As Long
  PokeInteger VarPtr(L), -1
  Main = L
End Function
