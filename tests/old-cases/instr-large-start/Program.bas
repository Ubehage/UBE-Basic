Function Main() As Long
  Dim Q As LongLong
  Q = 9223372036854775807
  If (InStr(2147483647, "abc", "a") = 0) And (InStr(Q, "abc", "a") = 0) And (InStr(Q, "abc", "") = Q) And (Err.Number = 0) Then Main = 1
End Function
