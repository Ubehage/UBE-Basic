Function Main() As Long
  Dim X As Long, I As Long, J As Long, N As Long, S As Long
  S = 1
  For I = 1 To 5 Step S
    S = 2
    X = X + 1
  Next
  Main = X * 10 + I
End Function
