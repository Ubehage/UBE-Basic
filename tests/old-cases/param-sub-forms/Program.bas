Dim G As Long
Sub SetG(ByVal V As Long)
  G = V
End Sub
Function Main() As Long
  SetG 5
  Main = G * 100
  Call SetG(6)
  Main = Main + G * 10
  SetG (7)
  Main = Main + G
End Function
