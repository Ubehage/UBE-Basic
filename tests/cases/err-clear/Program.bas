Function Main() As Long
  On Error Resume Next
  Dim B As Byte
  Dim X As Long
  X = 300
  B = X
  Main = Err * 10
  Err.Clear
  Main = Main + Err + 40
End Function
