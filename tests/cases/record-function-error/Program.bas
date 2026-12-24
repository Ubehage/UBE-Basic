Type TA
  B As Byte
  L As Long
End Type
Function MakeErr() As TA
  On Error Resume Next
  Dim V As Long
  V = 300
  MakeErr.L = 9
  MakeErr.B = V
End Function
Function Main() As Long
  Dim Y As TA
  Y.L = 42
  Y = MakeErr()
  Main = Err.Number * 10 + Y.L
End Function
