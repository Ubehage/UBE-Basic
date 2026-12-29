Dim G As Long
Sub SetG(ByVal V As Long)
  G = V
End Sub
Function F(ByVal A As Long) As Long
  SetG A
  F = A
End Function
Function Main() As Long
  F 5
  Main = G
End Function
