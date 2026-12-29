Type TR
  L As Long
End Type

Sub F(R() As TR)
  ReDim Preserve R(1 To 3)
  R(3).L = 8
End Sub

Function Main() As Long
  Dim A() As TR
  ReDim A(1 To 1)
  A(1).L = 2
  F A
  Main = A(1).L + A(3).L
End Function
