Dim Trace As Long
Sub Callee()
  On Error Resume Next
  Dim X As Long
  X = 1 \ X
  Trace = Trace + 1
End Sub
Function Main() As Long
  On Error GoTo Fail
  Callee
  Main = Trace * 100 + Err.Number + 6
  Exit Function
Fail:
  Main = 1000
End Function
