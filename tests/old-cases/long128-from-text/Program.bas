Function Main() As Long
  Dim A As Long128
  Dim S As String
  Dim R As Long

  On Error Resume Next
  S = "123456789012345678901234567890"
  A = S
  If (A = 123456789012345678901234567890) Then R = (R + 1)
  A = "-170141183460469231731687303715884105728"
  If (A = (-170141183460469231731687303715884105727 - 1)) Then R = (R + 2)
  A = " 170141183460469231731687303715884105727 "
  If (A = 170141183460469231731687303715884105727) Then R = (R + 4)
  A = 5
  A = "170141183460469231731687303715884105728"
  If ((Err.Number = 6) And (A = 5)) Then R = (R + 8)
  Err.Clear
  A = "abc"
  If ((Err.Number = 13) And (A = 5)) Then R = (R + 16)
  Err.Clear
  A = "1.7E+20"
  If (A = 170000000000000000000) Then R = (R + 32)
  A = "18446744073709551616.5"
  If (A = 18446744073709551616) Then R = (R + 64)
  A = "&HFFFFFFFFFFFFFFFF"
  If (A = -1) Then R = (R + 128)
  A = CLng128("99999999999999999999")
  If (A = 99999999999999999999) Then R = (R + 256)
  A = CLng128(1E+30)
  If (A = 1000000000000000019884624838656) Then R = (R + 512)
  A = 7
  A = CLng128("1E+39")
  If ((Err.Number = 6) And (A = 7)) Then R = (R + 1024)
  Err.Clear
  Main = R
End Function
