Function Twice(ByVal S As String) As String
  S = S & S
  Twice = S
End Function

Function Make(ByVal N As Long) As String
  Make = String$(N, "m")
End Function

Function Main() As Long
  Dim A(1 To 3) As String
  A(1) = "ab"
  A(2) = Twice(A(1))
  A(3) = Make(Len(A(2)))
  If A(1) = "ab" And A(2) = "abab" And A(3) = "mmmm" Then Main = 1
End Function
