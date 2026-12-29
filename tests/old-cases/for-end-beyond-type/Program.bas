Function Main() As Long
  On Error Resume Next
  Dim X As Long, K As Integer
  K = 7
  For K = 1 To 40000
    X = X + 1
  Next
  Main = X * 100 + K
End Function
