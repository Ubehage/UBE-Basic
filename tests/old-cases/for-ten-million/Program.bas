Function Main() As Long
  Dim X As LongLong, I As LongLong
  For I = 1 To 10000000
    X = X + 1
  Next
  Main = X - 9999990
End Function
