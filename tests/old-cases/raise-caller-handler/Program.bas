Sub S()
  Err.Raise 1001
End Sub
Function Main() As Long
  On Error GoTo Fail
  S
  Main = Main + 22
  Exit Function
Fail:
  Main = Err.Number
  Resume Next
End Function
