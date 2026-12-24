Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim L As LongLong
  S = "abc"
  L = 9223372036854775807
  Mid$(S, L + 1) = "X"
  If Err.Number = 6 And S = "abc" Then Main = 1
End Function
