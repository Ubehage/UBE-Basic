Dim Trace As Long
Sub S()
  Dim X As LongLong
  X = 3000000000
  Err.Raise X
  Trace = Trace + 10
End Sub
Function Main() As Long
  On Error Resume Next
  S
  Main = Trace + Err.Number
End Function
