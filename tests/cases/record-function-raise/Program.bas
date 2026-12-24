Type TA
  B As Byte
  L As Long
End Type
Function Fails() As TA
  Fails.L = 1
  Err.Raise 1000
End Function
Function Main() As Long
  On Error Resume Next
  Dim Y As TA
  Y.L = 42
  Y = Fails()
  Main = Err.Number + Y.L
End Function
