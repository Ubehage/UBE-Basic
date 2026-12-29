Function Main() As Long
  Dim A(3) As Long
  PokeLong VarPtr(A(3)), 8
  Main = A(3)
End Function
