Sub SetAll(B As Byte, I As Integer, L As Long, Q As LongLong, T As Boolean)
  B = 255
  I = -32768
  L = 2147483647
  Q = -9223372036854775807 - 1
  T = True
End Sub
Function Main() As Long
  Dim B As Byte, I As Integer, L As Long, Q As LongLong, T As Boolean
  SetAll B, I, L, Q, T
  If B = 255 And I = -32768 And L = 2147483647 And Q = -9223372036854775807 - 1 And T Then Main = 1
End Function
