Function Main() As Long
  If Mid$("abc", 2147483647) = "" And Mid$("abc", 2, 2147483647) = "bc" And Mid$("abc", 9223372036854775807) = "" And Mid$("abc", 3, 9223372036854775807) = "c" And Err.Number = 0 Then Main = 1
End Function
