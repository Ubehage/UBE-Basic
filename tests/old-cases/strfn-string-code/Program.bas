Function Main() As Long
  Dim S As String
  S = String$(3, 65)
  If S <> "AAA" Or String(2, 233) <> "éé" Or AscW(String$(1, 65535)) <> 65535 Or AscW(String$(1, 8364)) <> 8364 Then Exit Function
  S = String$(1000, 0)
  If Len(S) <> 1000 Or AscW(Right$(S, 1)) <> 0 Or String$(0, 65) <> "" Or String$(3, AscW("x")) <> "xxx" Then Exit Function
  If Err.Number = 0 Then Main = 1
End Function
