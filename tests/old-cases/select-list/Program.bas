Function Main() As Long
  Dim X As Long, Y As Long
  X = 3
  Select Case X
    Case 1
      Y = 1
    Case 2, 3
      Y = 2
    Case Else
      Y = 9
  End Select
  Main = Y
End Function
