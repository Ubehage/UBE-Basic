Function Main() As Long
  Dim M(1 To 2, 1 To 3) As Long
  Main = (VarPtr(M(1, 2)) - VarPtr(M(1, 1))) * 10 + VarPtr(M(2, 1)) - VarPtr(M(1, 1))
End Function
