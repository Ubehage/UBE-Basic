Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Main = 1
Later:
  Main = Main + 7
  Exit Function
Fail:
  Resume Later
End Function
