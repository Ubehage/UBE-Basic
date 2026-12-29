Function Main() As Long
  Dim X As LongLong
  On Error GoTo Failed
  X = -9223372036854775807 - 1
  X = Abs(X)
  Main = 1
  Exit Function
Failed:
  Main = Err.Number * 10
End Function
