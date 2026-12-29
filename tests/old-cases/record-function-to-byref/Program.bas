Type TA
  B As Byte
  L As Long
End Type
Function Make(ByVal V As Long) As TA
  Make.L = V
End Function
Function Twice(R As TA) As Long
  R.L = R.L * 2
  Twice = R.L
End Function
Function Main() As Long
  Dim Y As TA
  Y.L = 5
  Main = Twice(Make(21)) + Twice(Y) + Y.L
End Function
