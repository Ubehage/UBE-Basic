Function Main() As Long
  Dim N As Long
  GoTo Inside
  Do While N > 100
Inside:
    N = N + 1
  Loop
  Main = N
End Function
