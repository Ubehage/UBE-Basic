Function Main() As Long
  Dim S As String
  S = "abc"
  If Left$(S, 2) <> "ab" Or Left(S, 0) <> "" Or Left$(S, 5) <> "abc" Or Left$("", 0) <> "" Then Exit Function
  If Right$(S, 2) <> "bc" Or Right(S, 0) <> "" Or Right$(S, 9) <> "abc" Or Right$("", 3) <> "" Then Exit Function
  If Err.Number = 0 Then Main = 1
End Function
