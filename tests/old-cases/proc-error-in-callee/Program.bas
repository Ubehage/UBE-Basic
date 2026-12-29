Function F() As Long
  On Error Resume Next
  F = 7
  F = 9223372036854775807 * 2
  F = F + 1
End Function
Function Main() As Long
  On Error Resume Next
  Main = F
End Function
