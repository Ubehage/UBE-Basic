Sub Fails()
  On Error Resume Next
  Dim X As Long
  X = 1 \ X
End Sub
Sub FailsUp()
  Dim X As Long
  X = 1 \ X
End Sub
Function Main() As Long
  On Error Resume Next
  Fails
  If WasError Then Main = 1
  FailsUp
  If WasError Then Main = Main + 10
End Function
