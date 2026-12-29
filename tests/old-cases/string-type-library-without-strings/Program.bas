Type TS
  S As String
  L As Long
End Type

Function Main() As Long
  Dim X As TS
  X.L = 1
  Main = X.L
End Function
