Function Main() As Long
  Dim L As Long, P As LongPtr
  L = 8
  PokeLongPtr VarPtr(P), VarPtr(L)
  Main = PeekLong(P)
End Function
