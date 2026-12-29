Function Main() As Long
  On Error Resume Next
  Dim X As Long, B As Byte
  B = 7
  For B = 5 To 1 Step -1
    X = X + 1
  Next
  Main = X * 10 + B
End Function
