Type TR
  L As Long
End Type

Function Main() As Long
  Dim R() As TR
  ReDim R(2 To 4)
  R(4).L = 7
  Main = R(4).L + LBound(R)
End Function
