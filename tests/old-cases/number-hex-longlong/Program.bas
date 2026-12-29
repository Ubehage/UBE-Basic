Function Main() As Long
  Main = 100
  If Not ((&H100000000) = (4294967296)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((&HFFFFFFFFFFFFFFFF) = (-1)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((&H8000000000000000) = ((-9223372036854775807 - 1))) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((&H7FFFFFFFFFFFFFFF) = (9223372036854775807)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((&HFFFF&&) = (65535)) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((&HFFFFFFFF&&) = (4294967295)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((&H123456789ABCDEF0) = (1311768467463790320)) Then
    If Main = 100 Then Main = 7
  End If
  If Not ((&H0000000000000000FFFFFFFFF) = (68719476735)) Then
    If Main = 100 Then Main = 8
  End If
  If Not ((&H1&&) = (1)) Then
    If Main = 100 Then Main = 9
  End If
End Function
