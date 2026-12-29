Function VarPtr(A As Long) As Long
  VarPtr = 7
End Function
Function Main() As Long
  Dim L As Long
  Main = VarPtr(L)
End Function
