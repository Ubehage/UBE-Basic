Dim Trace As Long
Sub Callee()
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Exit Sub
Fail:
  Trace = Trace + 1
  Resume Next
End Sub
Function Main() As Long
  On Error GoTo Fail
  Callee
  Main = Trace + Err.Number
  Exit Function
Fail:
  Main = 1000
End Function
