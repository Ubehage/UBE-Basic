Function Main() As Long
  Dim I As Long
  Dim R As Single
  Randomize
  For I = 1 To 100000
    R = Rnd
    If (R < 0) Or (R >= 1) Then Exit Function
  Next I
  Randomize
  If (Rnd(-1) * 16777216 <> 3758214) Then Exit Function
  If (Rnd * 16777216 = 601393) Then Main = 1
End Function
