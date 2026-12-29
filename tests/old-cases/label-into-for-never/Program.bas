Function Main() As Long
  Dim I As Long
  Dim N As Long
  I = -2
  GoTo Inside
  For I = 1 To 3
Inside:
    N = N + 1
    If N > 50 Then Exit For
  Next I
  Main = N * 100 + I
End Function
