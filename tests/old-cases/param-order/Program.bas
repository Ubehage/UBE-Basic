Dim Order As Long
Function Mark(ByVal Digit As Long, ByVal V As Long) As Long
  Order = Order * 10 + Digit
  Mark = V
End Function
Function Sum3(ByVal A As Long, ByVal B As Long, ByVal C As Long) As Long
  Sum3 = A * 100 + B * 10 + C
End Function
Function Main() As Long
  Dim X As Long
  X = Sum3(Mark(1, 1), Mark(2, 2), Mark(3, 3))
  If X = 123 Then Main = Order
End Function
