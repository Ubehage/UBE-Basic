Function Main() As Long
  Dim X As Long, Y As Long
  X = 2
  Select Case X
    Case 2
      Select Case X + 1
        Case 3
          Y = 33
      End Select
      Y = Y + 1
  End Select
  Main = Y
End Function
