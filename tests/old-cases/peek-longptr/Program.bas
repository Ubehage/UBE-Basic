Function Main() As Long
  Dim L As Long, P As LongPtr
  L = 61
  P = VarPtr(L)
  Main = PeekLong(PeekLongPtr(VarPtr(P)))
End Function
