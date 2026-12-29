Function Main() As Long
  Dim X As Long, Y As Long
  X = 3
  Select Case X
    Case 3
      X = 4
      Y = 1
    Case 4
      Y = 2
  End Select
  Main = Y
End Function
