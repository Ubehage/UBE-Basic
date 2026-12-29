Function Main() As Long
  On Error Resume Next
  Dim S As String
  S = "kept"
  S = String$(-1, "a")
  If Err.Number <> 5 Or S <> "kept" Then Exit Function
  Err.Clear
  S = String$(2, "")
  If Err.Number = 5 And S = "kept" Then Main = 1
End Function
