Sub Fails()
  On Error Resume Next
  Dim X As Long
  X = 1 \ X
End Sub
Sub Quiet()
  On Error GoTo Fail
  Fails
  Exit Sub
Fail:
  Err.Clear
End Sub
Function Main() As Long
  Quiet
  Main = Err.Number
End Function
