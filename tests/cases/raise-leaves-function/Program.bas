Function F() As Long
  F = 1
  Err.Raise 1001
  F = 2
End Function
Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = 7
  X = F()
  Main = X * 10000 + Err.Number
End Function
