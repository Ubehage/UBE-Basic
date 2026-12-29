Type T1
  A As Byte
  B As Long
End Type
Type T2
  X As T1
  Y As Integer
  Z As T1
End Type
Type T3
  P As T2
  Q As Byte
  R As T2
End Type
Function Main() As Long
  Dim V As T3
  V.P.X.A = 1
  V.P.X.B = 2
  V.P.Y = 3
  V.P.Z.A = 4
  V.P.Z.B = 5
  V.Q = 6
  V.R.X.A = 7
  V.R.X.B = 8
  V.R.Y = 9
  V.R.Z.A = 10
  V.R.Z.B = 68
  Main = V.P.X.A + V.P.X.B + V.P.Y + V.P.Z.A + V.P.Z.B + V.Q + V.R.X.A + V.R.X.B + V.R.Y + V.R.Z.A + V.R.Z.B
End Function
