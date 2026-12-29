Function Main() As Long
  Dim X As Long, Y As Long
  Dim A As Long, B As Byte
  A = 2: B = 9
  X = 7
  Select Case X
    Case A
      Y = 1
    Case A To B
      Y = 2
  End Select
  Main = Y
End Function
