Function Main() As Long
  Dim X As Long
  On Error GoTo 100
  X = 1 \ X
  Main = 1
50 Main = Main + 7
  Exit Function
100 Resume 50
End Function
