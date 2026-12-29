Function B() As Byte
  B = 200
End Function
Function I() As Integer
  I = -300
End Function
Function Q() As LongLong
  Q = 5000000000
End Function
Function T() As Boolean
  T = True
End Function
Function Main() As Long
  If B + I = -100 Then Main = Main + 1
  If Q \ 1000000000 = 5 Then Main = Main + 1
  If T = -1 Then Main = Main + 1
End Function
