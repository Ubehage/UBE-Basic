Function Main() As Long
  On Error Resume Next
  Dim X As Long, K As Integer
  K = 7
  For K = 40000 To 1
    X = X + 1
  Next
  Main = X * 100 + K
End Function
