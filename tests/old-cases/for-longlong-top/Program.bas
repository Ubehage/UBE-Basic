Function Main() As Long
  On Error Resume Next
  Dim X As Long, L As LongLong
  For L = 9223372036854775805 To 9223372036854775807
    X = X + 1
  Next
  Main = X * 10 + (L - 9223372036854775800)
End Function
