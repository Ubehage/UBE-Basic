Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Main = 1
  Exit Function
Fail:
  Main = Err.Number + 100
End Function
