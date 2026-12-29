Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = 1 \ X
  X = 2
  X = X + 1
  If WasError Then Main = 1
End Function
