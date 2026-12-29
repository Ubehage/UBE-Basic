Dim Order As Long
Function MarkI(ByVal V As Long) As Long
  Order = Order * 10 + 1
  MarkI = V
End Function
Function MarkV(ByVal V As Long) As Long
  Order = Order * 10 + 2
  MarkV = V
End Function
Function Main() As Long
  Dim A(3) As Long
  A(MarkI(1)) = MarkV(5)
  Main = Order * 10 + A(1)
End Function
