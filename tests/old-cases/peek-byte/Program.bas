Function Main() As Long
  Dim L As Long
  L = &H1234
  Main = PeekByte(VarPtr(L)) * 100 + PeekByte(VarPtr(L) + 1)
End Function
