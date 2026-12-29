Const A = -7 \ 2
Const B = -7 Mod 2
Const C = 7 \ -2
Const D = 7 Mod -2
Const E = -8 \ -2

Function Main() As Long
  Main = 100
  If Not ((A) = (-3)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((B) = (-1)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((C) = (-3)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((D) = (1)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((E) = (4)) Then
    If Main = 100 Then Main = 5
  End If
End Function
