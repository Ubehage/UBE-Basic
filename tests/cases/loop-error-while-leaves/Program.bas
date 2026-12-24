Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  X = 5
  Do While 9223372036854775807 * 9223372036854775807 * 9223372036854775807 > X
    X = X + 1
  Loop
  Main = X
End Function
