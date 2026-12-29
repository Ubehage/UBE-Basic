Function Main() As Long
  On Error Resume Next
  Dim P As LongPtr
  P = 9223372036854775807
  P = P + 1
  Main = Err.Number
End Function
