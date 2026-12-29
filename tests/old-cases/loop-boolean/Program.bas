Function Main() As Long
  Dim B As Boolean, X As Long
  B = True
  Do While B
    X = X + 1
    B = X < 5
  Loop
  Main = X
End Function
