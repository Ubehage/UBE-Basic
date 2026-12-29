Function Main() As Long
  On Error Resume Next
  Dim A As LongLong
  Dim X As LongLong

  Main = 8
  A = 9223372036854775807
  X = -A * 2 \ 4
  If X < 0 Then Main = 1
End Function
