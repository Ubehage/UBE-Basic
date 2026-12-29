Private Sub Fail()
  Err.Raise 1000, , "Disk is on fire"
End Sub

Private Sub FailWithCall()
  Call Err.Raise(1001, , "In parentheses")
End Sub

Function Main() As Long
  On Error Resume Next
  Fail
  If (Err.Number <> 1000) Or (Err.Description <> "Disk is on fire") Then Exit Function
  FailWithCall
  If (Err.Number <> 1001) Or (Err.Description <> "In parentheses") Then Exit Function
  Main = 1
End Function
