Function Main() As Long
  Dim I As Long
  Dim N As Long
Again:
  I = I + 1
  N = (N + I) Mod 1000
  If I < 1000000 Then GoTo Again
  Main = N + 64
End Function
