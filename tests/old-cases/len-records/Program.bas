Type TA
  B As Byte
  L As Long
End Type
Type TB
  B As Byte
  I As Integer
  B2 As Byte
End Type
Type TN
  A As TA
  B As Byte
End Type
Type TF
  F As Boolean
  B As Byte
End Type
Type TE
  L As Long
  B As Byte
End Type
Function Main() As Long
  Dim X As TA, Q As TB, N As TN, F As TF, E As TE
  If Len(X) <> 8 Then Main = Main + 1
  If LenB(X) <> 8 Then Main = Main + 2
  If Len(Q) <> 6 Then Main = Main + 4
  If LenB(Q) <> 6 Then Main = Main + 8
  If Len(N) <> 12 Then Main = Main + 16
  If LenB(N) <> 12 Then Main = Main + 32
  If Len(F) <> 4 Then Main = Main + 64
  If LenB(F) <> 4 Then Main = Main + 128
  If Len(E) <> 8 Then Main = Main + 256
  If LenB(E) <> 8 Then Main = Main + 512
  If Len(N.A) <> 8 Then Main = Main + 1024
  If LenB(N.A) <> 8 Then Main = Main + 2048
  If Len(N.A.L) <> 4 Then Main = Main + 4096
  If LenB(N.A.B) <> 1 Then Main = Main + 8192
  Main = Main + 42
End Function
