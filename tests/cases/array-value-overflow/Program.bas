Dim Order As Long
Function MarkI(ByVal V As Long) As Long
  On Error Resume Next
  Order = Order * 10 + 1
  MarkI = V
End Function
Function MarkV(ByVal V As Long) As Long
  On Error Resume Next
  Order = Order * 10 + 2
  MarkV = V
End Function
Function Main() As Long
  On Error Resume Next
  Dim Y(3) As Byte
  Y(MarkI(1)) = MarkV(999)
  Main = Order * 100 + Err + Y(1)
End Function
