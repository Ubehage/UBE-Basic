Function Main() As Long
  Dim L As Long, P As LongPtr
  L = 42
  P = VarPtr(L)
  Main = PeekLong(P)
End Function
