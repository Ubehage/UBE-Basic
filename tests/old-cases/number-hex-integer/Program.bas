Function Main() As Long
  Main = 100
  If Not ((&HFFFF) = (-1)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((&H8000) = (-32768)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((&H7FFF) = (32767)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((&H0FFFF) = (-1)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((&H000000000000FFFF) = (-1)) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((&hff) = (255)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((&H0) = (0)) Then
    If Main = 100 Then Main = 7
  End If
  If Not ((&HFFFF%) = (-1)) Then
    If Main = 100 Then Main = 8
  End If
  If Not ((&H7FFF%) = (32767)) Then
    If Main = 100 Then Main = 9
  End If
  If Not ((&HaBc) = (2748)) Then
    If Main = 100 Then Main = 10
  End If
  If Not ((&H1) = (1)) Then
    If Main = 100 Then Main = 11
  End If
End Function
