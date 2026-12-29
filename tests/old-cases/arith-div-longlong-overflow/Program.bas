Function Main() As Long
  On Error Resume Next
  Dim L As LongLong
  L = -9223372036854775807 - 1
  L = L \ -1
  If L = -9223372036854775807 - 1 Then Main = 1
End Function
