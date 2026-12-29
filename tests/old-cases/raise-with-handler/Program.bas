Function Main() As Long
  On Error GoTo Fail
  Err.Raise 1001
  Main = 5
  Exit Function
Fail:
  Main = Err.Number
End Function
