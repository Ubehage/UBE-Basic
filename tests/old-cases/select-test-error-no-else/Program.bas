Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  Y = 4
  Select Case 9223372036854775807 * 9223372036854775807 * 9223372036854775807
    Case 1
      Y = 1
    Case Is > 0
      Y = 2
  End Select
  Main = Y
End Function
