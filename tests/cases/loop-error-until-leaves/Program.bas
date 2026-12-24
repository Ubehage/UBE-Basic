Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  Y = 4
  Do Until 9223372036854775807 * 9223372036854775807 * 9223372036854775807 > X
    Y = Y + 1
    If Y = 9 Then Exit Do
  Loop
  Main = Y + 1
End Function
