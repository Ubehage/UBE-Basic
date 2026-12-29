Function Main() As Long
  Dim X As Long
  X = 2
  If X = 1 Then GoTo One Else GoTo Two
One:
  Main = 10
Two:
  Main = Main + 21
End Function
