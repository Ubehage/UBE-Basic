Function Main() As Long
  On Error Resume Next
  Dim B As Byte
  B = Sgn(-3)
  Main = Err.Number
End Function
