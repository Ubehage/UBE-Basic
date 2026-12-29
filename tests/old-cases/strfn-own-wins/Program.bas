Function Left(ByVal N As Long) As Long
  Left = N * 2
End Function

Function Main() As Long
  If Left(5) = 10 And Left$("abc", 1) = "a" Then Main = 1
End Function
