Function Main() As Long
  Dim Q As LongLong
  Q = 1099511627783
  If PeekLongLong(VarPtr(Q)) = Q Then Main = PeekLong(VarPtr(Q) + 4) * 10 + PeekLong(VarPtr(Q))
End Function
