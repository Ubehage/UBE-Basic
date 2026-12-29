Dim X As Long
Const C = 2
Option Base 1
Dim Y(3) As Long
Function Main() As Long
  Dim Z(3) As Long
  Main = LBound(Y) * 10 + LBound(Z) + C * 100
End Function
