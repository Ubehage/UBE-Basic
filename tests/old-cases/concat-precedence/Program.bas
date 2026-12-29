Function Main() As Long
  If ("a" & 1 + 2) <> "a3" Then Exit Function
  If (1 + 2 & 3) <> "33" Then Exit Function
  If Not ("a" & 1 = "a1") Then Exit Function
  If "a" & "b" = "ab" Then Main = 1
End Function
