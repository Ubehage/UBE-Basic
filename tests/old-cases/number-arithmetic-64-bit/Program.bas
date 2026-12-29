Function Main() As Long
  Main = 100
  If Not ((&HFFFF + 1) = (0)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((&H7FFF + 1) = (32768)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((-&H8000) = (32768)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((&HFFFFFFFF + 1) = (0)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((-&HFFFF) = (1)) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((&H7FFFFFFF + 1) = (2147483648)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((&HFFFF& * &HFFFF&) = (4294836225)) Then
    If Main = 100 Then Main = 7
  End If
  If Not ((-&H8000000000000001) = (9223372036854775807)) Then
    If Main = 100 Then Main = 8
  End If
End Function
