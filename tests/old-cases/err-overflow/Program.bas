Function Main() As Long
  On Error Resume Next
  Dim B As Byte
  Dim X As Long
  X = 200
  B = X + 100
  Main = Err
End Function
