Type Format
  X As Long
End Type
Function Main() As Long
  Dim V As Format
  V.X = 5
  If (Format(3, "0") = "3") Then Main = V.X + 2
End Function
