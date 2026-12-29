Const C1 = (1 < 2)
Const C2 = (2 <= 2)
Const C3 = (3 <> 3)
Const C4 = (4 >= 5)
Const C5 = (-1 > -2)
Const C6 = (7 = 7)

Function Main() As Long
  Main = 100
  If Not ((C1) = (-1)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((C2) = (-1)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((C3) = (0)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((C4) = (0)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((C5) = (-1)) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((C6) = (-1)) Then
    If Main = 100 Then Main = 6
  End If
End Function
