Sub AddX(S As String)
  S = S & "x"
End Sub

Function Twice(ByVal S As String) As String
  Twice = S
  Twice = Twice & Twice
  If Len(Twice) > 2 Then Exit Function
  Twice = "short"
End Function

Function Built() As String
  AddX Built
  AddX Built
End Function

Function Main() As Long
  If Twice("ab") = "abab" Then Main = Main + 1
  If Twice("a") = "short" Then Main = Main + 2
  If Built() = "xx" Then Main = Main + 4
End Function
