Function Main() As Long
  Main = 100
  If Not ((&O77) = (63)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((&O177777) = (-1)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((&O100000) = (-32768)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((&O37777777777) = (-1)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((&O20000000000) = ((-2147483647 - 1))) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((&o17) = (15)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((&O0177777) = (-1)) Then
    If Main = 100 Then Main = 7
  End If
  If Not ((&O7&) = (7)) Then
    If Main = 100 Then Main = 8
  End If
  If Not ((&O177777&) = (65535)) Then
    If Main = 100 Then Main = 9
  End If
  If Not ((&O40000000000) = (4294967296)) Then
    If Main = 100 Then Main = 10
  End If
  If Not ((&O1777777777777777777777) = (-1)) Then
    If Main = 100 Then Main = 11
  End If
  If Not ((&O777777777777777777777) = (9223372036854775807)) Then
    If Main = 100 Then Main = 12
  End If
  If Not ((&O1000000000000000000000) = ((-9223372036854775807 - 1))) Then
    If Main = 100 Then Main = 13
  End If
  If Not ((&O177777&&) = (65535)) Then
    If Main = 100 Then Main = 14
  End If
  If Not ((&O0) = (0)) Then
    If Main = 100 Then Main = 15
  End If
End Function
