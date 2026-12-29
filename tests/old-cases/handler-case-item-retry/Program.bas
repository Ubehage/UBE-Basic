Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  Select Case 5
    Case 5 \ X
      Main = Main + 1
    Case 5
      Main = Main + 2
  End Select
  Exit Function
Fail:
  Main = 100
  X = 1
  Resume
End Function
