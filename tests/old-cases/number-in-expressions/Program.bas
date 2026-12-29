Function Main() As Long
  Main = 100
  If Not ((((5 * 33&) Xor (65 And &HFFFF&)) And &HFFFFFF) = (228)) Then
    If Main = 100 Then Main = 1
  End If
  If Not ((&HFF And 15) = (15)) Then
    If Main = 100 Then Main = 2
  End If
  If Not ((&H10 + &O10 + 10) = (34)) Then
    If Main = 100 Then Main = 3
  End If
  If Not ((300& * 200&) = (60000)) Then
    If Main = 100 Then Main = 4
  End If
  If Not ((&HFFFF And &HFF) = (255)) Then
    If Main = 100 Then Main = 5
  End If
  If Not ((&HFFFF& Or &H10000) = (131071)) Then
    If Main = 100 Then Main = 6
  End If
  If Not ((Not &H0) = (-1)) Then
    If Main = 100 Then Main = 7
  End If
End Function
