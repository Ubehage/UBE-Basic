Function Main() As Long
  Dim I As Long
Again:
  I = I + 1
  If I < 5 Then GoTo Again
  Main = I
End Function
