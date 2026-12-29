Const BIG = 3000000000 * 4
Const HALF = (9223372036854775807 \ 8) * 4
Const MAXLL As LongLong = &H7FFFFFFFFFFFFFFF
Const SMALL = 32767 + 1
Const MINLL = -9223372036854775807 - 1

Function Main() As Long
  Main = 100
  If Not ((BIG) = (12000000000)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((HALF) = (4611686018427387900)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((MAXLL) = (9223372036854775807)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((SMALL) = (32768)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((MINLL) = (-9223372036854775807 - 1)) Then
    If Main = 100 Then Main = 5
  End If
End Function
