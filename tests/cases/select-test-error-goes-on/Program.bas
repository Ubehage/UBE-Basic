Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  Select Case 9223372036854775807 * 9223372036854775807 * 9223372036854775807
    Case Else
      Y = 2
  End Select
  Main = Y + 5
End Function
