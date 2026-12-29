Function Main() As Long
  Dim B As Boolean
  B = True
  If ("x" & True) <> "xTrue" Then Exit Function
  If ("x" & False) <> "xFalse" Then Exit Function
  If ("x" & (1 = 1)) <> "xTrue" Then Exit Function
  If ("x" & B) <> "xTrue" Then Exit Function
  If ("x" & Not B) <> "xFalse" Then Exit Function
  If ("x" & (B And True)) <> "xTrue" Then Exit Function
  If ("x" & (B Xor False)) <> "xTrue" Then Exit Function
  If ("x" & (B And 3)) <> "x3" Then Exit Function
  If ("x" & Not 0) <> "x-1" Then Exit Function
  If ("x" & -True) <> "x1" Then Exit Function
  If ("x" & (True + True)) <> "x-2" Then Exit Function
  Main = 1
End Function
