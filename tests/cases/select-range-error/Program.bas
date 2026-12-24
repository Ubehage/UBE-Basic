Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  X = 3
  Select Case X
    Case 1 To 9223372036854775807 * 9223372036854775807 * 9223372036854775807
      Y = 2
    Case Else
      Y = 9
  End Select
  Main = Y
End Function
