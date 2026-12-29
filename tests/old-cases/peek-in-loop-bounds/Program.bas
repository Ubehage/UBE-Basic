Function Main() As Long
  Dim L As Long, I As Long, S As Long
  L = 4
  For I = 1 To PeekLong(VarPtr(L))
    PokeLong VarPtr(S), PeekLong(VarPtr(S)) + I
  Next I
  Main = S
End Function
