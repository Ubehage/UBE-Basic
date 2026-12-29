Function Main() As Long
  Dim X As Long, Y As Long
  X = 3
  Select Case X
    Case Is = 3
      Y = Y + 1
  End Select
  Select Case X
    Case Is <> 4
      Y = Y + 2
  End Select
  Select Case X
    Case Is < 4
      Y = Y + 4
  End Select
  Select Case X
    Case Is > 2
      Y = Y + 8
  End Select
  Select Case X
    Case Is <= 3
      Y = Y + 16
  End Select
  Select Case X
    Case Is >= 3
      Y = Y + 32
  End Select
  Select Case X
    Case Is < 3
      Y = Y + 64
  End Select
  Main = Y
End Function
