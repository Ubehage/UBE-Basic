Dim Trace As Long
Sub Fails()
  On Error Resume Next
  Dim B As Byte
  Dim X As Long
  X = 300
  B = X
  Trace = Trace + 1
End Sub
Function Main() As Long
  Fails
  Main = Trace * 1000 + 100 + Err.Number
End Function
