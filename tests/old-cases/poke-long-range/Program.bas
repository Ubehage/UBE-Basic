Function Main() As Long
  On Error Resume Next
  Dim L As Long
  PokeLong VarPtr(L), 2147483648
  Main = Err * 10 + L
End Function
