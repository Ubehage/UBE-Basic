Function Main() As Long
  Dim I As Long, X As LongLong
  For I = 1 To 1000000
    X = X + I \ 7 - I Mod 7
  Next
  Main = X Mod 1000
End Function
