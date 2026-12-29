Const A = 5
Const F = &HFFFF
Const H = Not 0
Const I = (3 > 2)
Const J = True
Const M As Boolean = 5
Const N = -A
Const P As Integer = 3 Xor 5
Const Q As Long = &HFFFF
Const G As Byte = 200
Const Z As Boolean = 0
Const E = 5 Eqv 3
Const IM = 0 Imp 5
Const O = 12 Or 3
Const AN = 12 And 6

Function Main() As Long
  Main = 100
  If Not ((F) = (-1)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((H) = (-1)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((I) = (True)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((J) = (True)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((M) = (-1)) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((N) = (-5)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((P) = (6)) Then
    If Main = 100 Then Main = 7
  End If
  If Not ((Q) = (-1)) Then
    If Main = 100 Then Main = 8
  End If
  If Not ((G) = (200)) Then
    If Main = 100 Then Main = 9
  End If
  If Not ((Z) = (False)) Then
    If Main = 100 Then Main = 10
  End If
  If Not ((E) = ((5 Eqv 3))) Then
    If Main = 100 Then Main = 11
  End If
  If Not ((IM) = ((0 Imp 5))) Then
    If Main = 100 Then Main = 12
  End If
  If Not ((O) = (15)) Then
    If Main = 100 Then Main = 13
  End If
  If Not ((AN) = (4)) Then
    If Main = 100 Then Main = 14
  End If
End Function
