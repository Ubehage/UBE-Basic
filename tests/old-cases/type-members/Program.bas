Type TAll
  B As Byte
  I As Integer
  L As Long
  LL As LongLong
  P As LongPtr
  F As Boolean
End Type
Function Main() As Long
  Dim X As TAll
  X.B = 255
  X.I = -32768
  X.L = 2147483647
  X.LL = -9223372036854775807
  X.P = 9223372036854775807
  X.F = True
  If (X.B = 255) And (X.I = -32768) And (X.L = 2147483647) And (X.LL = -9223372036854775807) And (X.P = 9223372036854775807) And X.F Then Main = 1
End Function
