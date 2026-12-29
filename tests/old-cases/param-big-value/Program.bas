Function F(ByVal Q As LongLong) As Long
  On Error Resume Next
  F = 1
End Function
Function Main() As Long
  On Error Resume Next
  Main = 4
  Main = F(9223372036854775807 * 2)
End Function
