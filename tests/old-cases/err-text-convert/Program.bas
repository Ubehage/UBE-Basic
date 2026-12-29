Private Sub Fail()
  Err.Raise 5, , True
End Sub

Private Sub DoNothing()
  Err.Raise 5, , ""
End Sub

Function Main() As Long
  On Error Resume Next
  Err.Description = 42
  If (Err.Description <> "42") Then Exit Function
  Fail
  If (Err.Description <> "True") Then Exit Function
  DoNothing
  If (Err.Number <> 5) Or (Err.Description <> "") Then Exit Function
  Main = 1
End Function
