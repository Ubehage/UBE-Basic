Function Main() As Long
  If Left$(Mid$("abcdef", 2), 2) <> "bc" Or Len(Mid$("abcdef", 2)) <> 5 Or LenB(Left$("abc", 2)) <> 4 Then Exit Function
  If Mid$("ab" & "cd", 2, 2) <> "bc" Or ChrW$(AscW("a") + 1) <> "b" Or ("x" & Left$("abc", 1)) <> "xa" Then Exit Function
  If String$(2, Mid$("xyz", 2)) <> "yy" Or AscW(Right$("abc", 1)) <> 99 Then Exit Function
  Main = 1
End Function
