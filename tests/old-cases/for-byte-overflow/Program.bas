Function Main() As Long
  On Error Resume Next
  Dim X As Long, B As Byte
  For B = 250 To 255
    X = X + 1
  Next
  Main = X * 1000 + B
End Function
