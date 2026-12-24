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
  Dim A(3) As Long
  A(MarkI(99)) = MarkV(5)
  Main = Order * 100 + Err
End Function
