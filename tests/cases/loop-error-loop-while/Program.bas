Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  Do
    Y = Y + 1
  Loop While 9223372036854775807 * 9223372036854775807 * 9223372036854775807 > X
  Main = Y
End Function
