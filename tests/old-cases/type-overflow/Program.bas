Type TA
  B As Byte
  L As Long
End Type
Function Main() As Long
  On Error Resume Next
  Dim X As TA
  Dim V As Long
  X.B = 1
  V = 300
  X.B = V
  Main = Err.Number * 10 + X.B
End Function
