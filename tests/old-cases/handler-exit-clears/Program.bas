Sub ByExit()
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Exit Sub
Fail:
  Exit Sub
End Sub
Sub ByEnd()
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Exit Sub
Fail:
End Sub
Function Main() As Long
  ByExit
  Main = Err.Number
  ByEnd
  Main = Main + Err.Number
End Function
