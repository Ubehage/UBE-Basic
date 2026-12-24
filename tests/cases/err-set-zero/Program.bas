Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = 1 \ X
  Err.Number = 0
  Main = Err
End Function
