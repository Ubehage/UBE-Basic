Function Main() As Long
  If Mid$("abc", 2) = "bc" And String$(2, "a") = "aa" And AscW(ChrW$(66)) = 66 And Left$("ab", 1) = "a" And Right$("ab", 1) = "b" Then Main = 1
End Function
