Function Main() As Long
  Dim X As Long, I As Long, J As Long, N As Long, S As Long
  N = 2
  For I = N - 1 To N * 5 Step N + 1
    X = X + 1
  Next
  Main = X
End Function
