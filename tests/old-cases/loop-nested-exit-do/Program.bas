Function Main() As Long
  Dim X As Long, Y As Long
  Do While X < 3
    X = X + 1
    Do
      Y = Y + 1
      Exit Do
    Loop
  Loop
  Main = X * 10 + Y
End Function
