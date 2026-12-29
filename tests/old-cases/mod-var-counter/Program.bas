Dim A As Long, B As Long
Function Main() As Long
  For A = 1 To 3: B = B + A: Next
  Main = A * 10 + B
End Function
