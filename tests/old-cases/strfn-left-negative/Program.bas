Function Main() As Long
  On Error Resume Next
  Dim S As String
  S = "kept"
  S = Left$("abc", -1)
  If Err.Number <> 5 Or S <> "kept" Then Exit Function
  Err.Clear
  S = Right("abc", -1)
  If Err.Number = 5 And S = "kept" Then Main = 1
End Function
