Function Main() As Long
  On Error Resume Next
  Dim B As Byte
  Dim X As Long
  X = 300
  B = X
  X = 0
  X = 1 Mod X
  Main = Err.Number
End Function
