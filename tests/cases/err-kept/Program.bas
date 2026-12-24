Function Main() As Long
  On Error Resume Next
  Dim B As Byte
  Dim X As Long
  X = 300
  B = X
  X = 1
  X = X + 1
  If X = 2 Then X = 3
  Main = Err.Number
End Function
