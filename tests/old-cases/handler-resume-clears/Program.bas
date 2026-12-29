Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Main = Err.Number + 5
  Exit Function
Fail:
  Resume Next
End Function
