Function Main() As Long
  Dim A(3) As Long, Y(3) As Byte
  Main = (VarPtr(A(1)) - VarPtr(A(0))) * 10 + VarPtr(Y(3)) - VarPtr(Y(2))
End Function
