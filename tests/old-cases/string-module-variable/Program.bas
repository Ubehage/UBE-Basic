Private G As String

Sub SetIt()
  G = "mod"
End Sub

Function Main() As Long
  SetIt
  Main = Len(G)
End Function
