Dim Order As Long
Function Mark(ByVal Digit As Long, ByVal V As Long) As Long
  On Error Resume Next
  Order = Order * 10 + Digit
  Mark = V
End Function
Sub Two(ByVal B As Byte, ByVal C As Long)
  On Error Resume Next
End Sub
Function Main() As Long
  On Error Resume Next
  Two 300 + Mark(1, 0), Mark(2, 0)
  Main = Order
End Function
