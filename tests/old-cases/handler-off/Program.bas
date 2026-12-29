Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  On Error GoTo 0
  X = 1 \ X
  Main = Main + 5
  Exit Function
Fail:
  Main = 1000
  Resume Next
End Function
