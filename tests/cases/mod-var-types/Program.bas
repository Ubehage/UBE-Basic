Dim B As Byte, I As Integer
Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = 300
  B = 7
  B = X
  I = X * 1000
  Main = B + I
End Function
