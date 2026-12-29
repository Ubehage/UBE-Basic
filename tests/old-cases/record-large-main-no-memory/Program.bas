Type Giant
  Name As String
  Data(1 To 300000000) As Long
End Type

Function Main() As Long
  Dim G As Giant
  G.Data(1) = 1
  Main = G.Data(1)
End Function
