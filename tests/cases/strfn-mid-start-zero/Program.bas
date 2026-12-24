Function Main() As Long
  On Error Resume Next
  Dim S As String
  S = "kept"
  S = Mid$("abc", 0)
  If Err.Number <> 5 Or S <> "kept" Then Exit Function
  Err.Clear
  S = Mid$("abc", -1, 1)
  If Err.Number = 5 And S = "kept" Then Main = 1
End Function
