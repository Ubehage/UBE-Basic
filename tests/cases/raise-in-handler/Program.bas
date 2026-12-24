Dim Trace As Long
Sub S()
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Trace = Trace + 100
  Exit Sub
Fail:
  Trace = Trace + 1
  Err.Raise Err.Number + 1000
  Trace = Trace + 10
End Sub
Function Main() As Long
  On Error Resume Next
  S
  Main = Trace * 100 + Err.Number - 1000 + 1001
End Function
