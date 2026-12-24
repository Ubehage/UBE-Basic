Dim Trace As Long
Sub S()
  Trace = Trace + 1
  Err.Raise 5
  Trace = Trace + 10
End Sub
Function Main() As Long
  On Error Resume Next
  S
  Main = Trace * 1000 + 100 + Err.Number
End Function
