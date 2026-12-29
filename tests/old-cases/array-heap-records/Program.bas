Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  Dim T(20000) As TA
  T(20000).L = 3
  T(1).B = 2
  Main = T(20000).L * 100 + T(1).B * 10 + VarPtr(T(1)) - VarPtr(T(0))
End Function
