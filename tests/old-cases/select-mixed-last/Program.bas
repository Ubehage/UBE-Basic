Function Main() As Long
  Dim X As Long, Y As Long
  X = 200
  Select Case X
    Case 1, 4 To 6, Is > 100
      Y = 1
  End Select
  Main = Y
End Function
