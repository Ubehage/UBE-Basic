Function Main() As Long
  On Error Resume Next
  Dim X As Long, Y As Long
  X = 1
  Select Case X
    Case 1
      Y = 3
      Y = 9223372036854775807 * 2
  End Select
  Main = Y
End Function
