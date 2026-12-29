Function Main() As Long
  On Error Resume Next
  Dim X As LongLong
  X = 9223372036854775807
  Main = 9
  Main = Sgn(X * 2)
  Main = Err.Number
End Function
