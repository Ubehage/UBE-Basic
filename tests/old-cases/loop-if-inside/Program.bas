Function Main() As Long
  Dim X As Long, Y As Long
  Do While X < 6
    X = X + 1
    If X > 3 Then
      Y = Y + 2
    Else
      Y = Y + 2
    End If
  Loop
  Main = Y
End Function
