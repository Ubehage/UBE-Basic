Function Main() As Long
  Main = 100
  If Not ((5%) = (5)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((5&) = (5)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((5&&) = (5)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((00012%) = (12)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((32767%) = (32767)) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((2147483647&) = (2147483647)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((9223372036854775807&&) = (9223372036854775807)) Then
    If Main = 100 Then Main = 7
  End If
  If Not ((-5%) = (0 - 5)) Then
    If Main = 100 Then Main = 8
  End If
  If Not ((0%) = (0)) Then
    If Main = 100 Then Main = 9
  End If
  If Not ((-32767%) = (-32767)) Then
    If Main = 100 Then Main = 10
  End If
End Function
