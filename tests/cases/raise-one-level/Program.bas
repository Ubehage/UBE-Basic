Dim Trace As Long
Sub Inner()
  Trace = Trace + 10
  Err.Raise 1001
  Trace = Trace + 100
End Sub
Sub Outer()
  On Error Resume Next
  Trace = Trace + 1
  Inner
  Trace = Trace + 1000
End Sub
Function Main() As Long
  Outer
  If Err.Number = 1001 Then Main = Trace
End Function
