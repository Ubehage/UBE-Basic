Function Main() As Long
  Dim L As Long
  L = -1
  Main = PeekByte(VarPtr(L) + 3)
End Function
