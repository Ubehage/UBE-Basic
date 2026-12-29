Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Exit Function
Fail:
  Main = Main + 10
  X = 1 \ X
End Function
