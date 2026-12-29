Function Main() As Long
  Dim S As String
  S = "a"
  S = "" & ""
  If Len(S) = 0 And PeekLongPtr(VarPtr(S)) <> 0 And S = "" And ("" & "x") = "x" And ("x" & "") = "x" Then Main = 1
End Function
