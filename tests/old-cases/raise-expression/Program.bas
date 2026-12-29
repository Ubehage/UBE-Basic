Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1000
  Err.Raise X + 42
  Exit Function
Fail:
  Main = Err.Number
End Function
