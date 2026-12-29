Function Main() As Long
  If String$(3, "ab") = "aaa" And String(2, "x") = "xx" And String$(0, "a") = "" And Len(String$(1000, "z")) = 1000 And Right$(String$(1000, "z"), 1) = "z" Then Main = 1
End Function
