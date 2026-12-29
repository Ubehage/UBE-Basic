Dim Order As Long
Function Mark(ByVal Digit As Long) As Long
  Order = Order * 10 + Digit
  Mark = Digit
End Function
Function Main() As Long
  Dim Y As Long
  Y = Mark(1) + Mark(2) * Mark(3)
  Main = Order
End Function
