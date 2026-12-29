Function Main() As Long
  Dim X As Long, Y As Long
  Do
    X = X + 1
    While 1 = 1
      Do
        Y = Y + 1
        If Y = 4 Then Exit Loop
      Loop
    Wend
  Loop
  Main = X * 10 + Y
End Function
