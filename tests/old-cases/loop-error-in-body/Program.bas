Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  Do While X < 3
    X = X + 1
    Y = 9223372036854775807 * 2
  Loop
  Main = X
End Function
