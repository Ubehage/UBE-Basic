Function Main() As Long
  Main = 100
  If Not ((&HFFFF&) = (65535)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((&H8000&) = (32768)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((&H10000) = (65536)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((&HFFFFFFFF) = (-1)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((&H80000000) = ((-2147483647 - 1))) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((&H7FFFFFFF) = (2147483647)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((&HFFFFFFFF&) = (-1)) Then
    If Main = 100 Then Main = 7
  End If
  If Not ((&HF&) = (15)) Then
    If Main = 100 Then Main = 8
  End If
  If Not ((&H00000000FFFFFFFF) = (-1)) Then
    If Main = 100 Then Main = 9
  End If
End Function
