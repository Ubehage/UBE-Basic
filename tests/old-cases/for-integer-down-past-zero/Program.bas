Function Main() As Long
  Dim X As Long, K As Integer
  For K = 3 To 0 Step -1
    X = X + 1
  Next
  Main = X * 10 + K
End Function
