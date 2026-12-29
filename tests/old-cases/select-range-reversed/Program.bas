Function Main() As Long
  Dim X As Long, Y As Long
  X = 3
  Select Case X
    Case 5 To 1
      Y = 1
    Case Else
      Y = 2
  End Select
  Main = Y
End Function
