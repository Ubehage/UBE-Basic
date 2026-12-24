Function Main() As Long
  On Error Resume Next
  Dim L As Long
  L = -2147483647 - 1
  L = Abs(L)
  If L = -2147483647 - 1 Then Main = Err.Number
End Function
