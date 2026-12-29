Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  Select Case 1 \ X
    Case 0
      Main = Main + 1
    Case Else
      Main = Main + 3
  End Select
  Exit Function
Fail:
  Main = 100
  Resume Next
End Function
