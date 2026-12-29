Function Main() As Long
  Dim L As Long
  L = -5
  Main = PeekLong(VarPtr(L)) + 10
End Function
