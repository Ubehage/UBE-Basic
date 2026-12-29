Dim Trace As Long
Sub S()
  On Error Resume Next
  Trace = Trace + 1
  Err.Raise 5
  Trace = Trace + 10
End Sub
Function Main() As Long
  S
  Main = Trace
End Function
