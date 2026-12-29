Sub Mix(ByVal A As Long, B As Long, ByVal C As Long)
  A = 0
  B = B * 5
  C = 0
End Sub
Function Main() As Long
  Dim A As Long, B As Long, C As Long
  A = 1
  B = 3
  C = 2
  Mix A, B, C
  Main = A * 100 + B * 10 + C
End Function
