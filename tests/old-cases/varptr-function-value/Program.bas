Function F() As Long
  F = 9
  F = PeekLong(VarPtr(F)) + 1
End Function
Function Main() As Long
  Main = F()
End Function
