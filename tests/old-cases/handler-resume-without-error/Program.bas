Function Main() As Long
  On Error GoTo Fail
  Main = 1
Fail:
  Main = Main + Err.Number
  If Main > 100 Then Exit Function
  Resume Next
End Function
