Type TA
  B As Byte
  L As Long
End Type
Function Make() As TA
End Function
Function Main() As Long
  Main = VarPtr(Make().L)
End Function
