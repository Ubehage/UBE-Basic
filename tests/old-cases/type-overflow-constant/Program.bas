Type TA
  B As Byte
  I As Integer
End Type
Function Main() As Long
  On Error Resume Next
  Dim X As TA
  X.I = 256
  X.B = X.I
  Main = Err.Number
End Function
