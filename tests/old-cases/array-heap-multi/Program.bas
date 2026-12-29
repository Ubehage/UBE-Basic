Function Main() As Long
  Dim M(1 To 300, 1 To 300) As Long
  M(300, 300) = 4
  M(1, 2) = 5
  Main = M(300, 300) * 10 + M(1, 2) + (VarPtr(M(1, 2)) - VarPtr(M(1, 1))) * 100
End Function
