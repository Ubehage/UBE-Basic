Function Main() As Long
  On Error Resume Next
  Dim L As Long
  L = 3
  PokeByte VarPtr(L), 256
  Main = Err * 10 + L
End Function
