Dim G As Long
Dim Seen As Long
Sub IncAndRead(V As Long)
  V = V + 1
  Seen = G
End Sub
Function Main() As Long
  G = 1
  IncAndRead G
  Main = G * 10 + Seen
End Function
