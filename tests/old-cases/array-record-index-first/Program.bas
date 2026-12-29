Type TA
  B As Byte
  L As Long
End Type
Dim Order As Long
Function MarkI(ByVal V As Long) As Long
  Order = Order * 10 + 1
  MarkI = V
End Function
Function MarkV(ByVal V As Long) As Long
  Order = Order * 10 + 2
  MarkV = V
End Function
Function MakeV(ByVal V As Long) As TA
  Order = Order * 10 + 2
  MakeV.L = V
End Function
Function Main() As Long
  Dim T(3) As TA
  T(MarkI(1)) = MakeV(5)
  Main = Order * 10 + T(1).L
End Function
