Function Main() As Long
  On Error Resume Next
  Dim L As LongLong
  Dim S As String
  L = 9223372036854775807
  S = "kept"
  S = Mid$("abc", L + 1)
  If Err.Number <> 6 Or S <> "kept" Then Exit Function
  Err.Clear
  S = Mid$("abc", 1, -L - 2)
  If Err.Number = 6 And S = "kept" Then Main = 1
End Function
