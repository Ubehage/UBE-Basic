Const I As Integer = -32768
Const L As Long = -2147483648
Const B As Byte = 0
Const LL As LongLong = -9223372036854775808
Const U = 2147483648

Function Main() As Long
  Main = 100
  If Not ((I) = (-32768)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((L) = (-2147483647 - 1)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((B) = (0)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((LL) = (-9223372036854775807 - 1)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((U) = (2147483647 + 1)) Then
    If Main = 100 Then Main = 5
  End If
End Function
