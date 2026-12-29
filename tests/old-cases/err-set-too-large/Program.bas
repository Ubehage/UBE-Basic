Function Main() As Long
  On Error Resume Next
  Dim X As LongLong
  X = 3000000000
  Err.Number = X
  Main = Err
End Function
