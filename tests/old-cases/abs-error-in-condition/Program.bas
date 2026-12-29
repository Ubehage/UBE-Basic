Function Main() As Long
  On Error Resume Next
  Dim X As LongLong
  X = -9223372036854775807 - 1
  If Abs(X) > 0 Then Main = 1 Else Main = 2
End Function
