Function Main() As Long
  On Error Resume Next
  Dim S As String
  S = String$(100000000, "a")
  If Err.Number <> 7 Or Len(S) <> 0 Then Exit Function
  Err.Clear
  S = String$(9223372036854775807, "a")
  If Err.Number <> 7 Or Len(S) <> 0 Then Exit Function
  Err.Clear
  S = String$(10000000, "a")
  If Err.Number = 0 And Len(S) = 10000000 Then Main = 1
End Function
