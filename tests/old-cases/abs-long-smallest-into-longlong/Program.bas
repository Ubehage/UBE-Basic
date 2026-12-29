Function Main() As Long
  Dim L As Long
  Dim X As LongLong
  L = -2147483647 - 1
  X = Abs(L)
  If X = 2147483648 Then Main = 1
End Function
