Dim G As Long
Sub S(V As Long)
  V = V + 1
  G = G + 1
End Sub
Function Main() As Long
  Dim X As Integer
  S (X)
  Call S((X))
  Main = G + X
End Function
