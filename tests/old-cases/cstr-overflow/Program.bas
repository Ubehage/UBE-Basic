Function Main() As Long
  On Error Resume Next
  Dim Q As LongLong
  Dim N As Long
  Q = 9223372036854775807
  N = 7
  N = Len(CStr(Q + 1))
  If (Err.Number = 6) And (N = 7) Then Main = 1
End Function
