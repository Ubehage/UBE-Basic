Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  Main = 2
  X = 1 \ X
  Main = Main + 10
  Exit Function
Fail:
  Main = Main + 200
  Resume Next
End Function
