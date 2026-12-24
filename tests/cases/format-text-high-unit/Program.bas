Function Main() As Long
  Dim N As Long
  If Format("ab", "@" & ChrW(&HAC00) & "@") = "a" & ChrW(&HAC00) & "b" Then N = N + 1
  If Format("ab", "@\" & ChrW(&HFFFD) & "@") = "a" & ChrW(&HFFFD) & "b" Then N = N + 2
  If Format("ab", "@""" & ChrW(&H8000) & """@") = "a" & ChrW(&H8000) & "b" Then N = N + 4
  If Format(ChrW(&HAC00) & "b", "@@") = ChrW(&HAC00) & "b" Then N = N + 8
  Main = N
End Function
