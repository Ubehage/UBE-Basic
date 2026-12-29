Function Main() As Long
  Dim B As Byte, I As Integer, L As Long, Q As LongLong
  B = 200: I = -30000: L = 1000000: Q = 5000000000
  Main = B \ 25 + I \ 10000 + L \ 1000000 + Q Mod 3 + Q \ 5000000000
End Function
