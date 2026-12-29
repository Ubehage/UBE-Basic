Function Main() As Long
  Dim L As Long
  L = 123456789
  Main = PeekLong(VarPtr(L)) - 123456700
End Function
