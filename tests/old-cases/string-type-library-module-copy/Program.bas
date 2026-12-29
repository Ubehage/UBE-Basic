Type TS
  S As String
  L As Long
End Type

Private G As TS, H As TS

Function Main() As Long
  H.L = 2
  G = H
  Main = G.L
End Function
