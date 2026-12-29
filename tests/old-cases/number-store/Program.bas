Function Main() As Long
  Dim B As Byte
  Dim I As Integer
  Dim L As Long
  Dim LL As LongLong
  B = &HFF
  I = &HFFFF
  L = &HFFFFFFFF
  LL = &HFFFFFFFFFFFFFFFF
  If B = 255 And I = -1 And L = -1 And LL = -1 Then Main = 100
End Function
