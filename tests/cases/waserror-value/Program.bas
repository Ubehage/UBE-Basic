Function Main() As Long
  On Error Resume Next
  Dim X As Long
  Dim B As Boolean
  X = 1 \ X
  B = WasError
  Main = -B
End Function
