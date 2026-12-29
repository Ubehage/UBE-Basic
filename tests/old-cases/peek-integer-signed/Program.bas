Function Main() As Long
  Dim L As Long
  L = 65535
  Main = PeekInteger(VarPtr(L)) + 10
End Function
