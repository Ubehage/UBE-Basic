Function Main() As Long
  Dim I As Long128
  Dim Big As Long128
  Dim B As Byte
  Dim K As Long
  Dim S As Long
  Dim N As Long
  Dim X As Long
  Dim R As Long

  On Error Resume Next
  K = -3
  S = 2
  For I = K To 3 Step S
    N = (N + 1)
  Next I
  If ((N = 4) And (I = 5)) Then R = (R + 1)
  Big = 300
  N = 0
  For B = 1 To Big
    N = (N + 1)
  Next B
  If ((Err.Number = 6) And (N = 0) And (B = 0)) Then R = (R + 2)
  Err.Clear
  Big = 7
  For B = 1 To Big
    N = (N + 1)
  Next B
  If ((N = 7) And (B = 8)) Then R = (R + 4)
  Big = 100000000000000000000
  If ((Big \ K) = -33333333333333333333) Then R = (R + 8)
  If ((Big Mod K) = 1) Then R = (R + 16)
  X = -7
  If ((X * Big) = -700000000000000000000) Then R = (R + 32)
  Big = 123
  X = Big
  If (X = 123) Then R = (R + 64)
  Big = 300000000000
  X = Big
  If ((Err.Number = 6) And (X = 123)) Then R = (R + 128)
  Main = R
End Function
