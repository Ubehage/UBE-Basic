VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Wide"
'A class whose Class_Terminate has a frame of about 765 KB (47 records of 16 KB, one of 4 KB and 36 of 256 bytes),
'whose addresses are read, so that the frame is real on the stack.
Option Explicit

'Counts its end.
Private Sub Class_Terminate()
  Dim F1 As TG
  Dim F2 As TG
  Dim F3 As TG
  Dim F4 As TG
  Dim F5 As TG
  Dim F6 As TG
  Dim F7 As TG
  Dim F8 As TG
  Dim F9 As TG
  Dim F10 As TG
  Dim F11 As TG
  Dim F12 As TG
  Dim F13 As TG
  Dim F14 As TG
  Dim F15 As TG
  Dim F16 As TG
  Dim F17 As TG
  Dim F18 As TG
  Dim F19 As TG
  Dim F20 As TG
  Dim F21 As TG
  Dim F22 As TG
  Dim F23 As TG
  Dim F24 As TG
  Dim F25 As TG
  Dim F26 As TG
  Dim F27 As TG
  Dim F28 As TG
  Dim F29 As TG
  Dim F30 As TG
  Dim F31 As TG
  Dim F32 As TG
  Dim F33 As TG
  Dim F34 As TG
  Dim F35 As TG
  Dim F36 As TG
  Dim F37 As TG
  Dim F38 As TG
  Dim F39 As TG
  Dim F40 As TG
  Dim F41 As TG
  Dim F42 As TG
  Dim F43 As TG
  Dim F44 As TG
  Dim F45 As TG
  Dim F46 As TG
  Dim F47 As TG
  Dim F48 As TF
  Dim F49 As TD
  Dim F50 As TD
  Dim F51 As TD
  Dim F52 As TD
  Dim F53 As TD
  Dim F54 As TD
  Dim F55 As TD
  Dim F56 As TD
  Dim F57 As TD
  Dim F58 As TD
  Dim F59 As TD
  Dim F60 As TD
  Dim F61 As TD
  Dim F62 As TD
  Dim F63 As TD
  Dim F64 As TD
  Dim F65 As TD
  Dim F66 As TD
  Dim F67 As TD
  Dim F68 As TD
  Dim F69 As TD
  Dim F70 As TD
  Dim F71 As TD
  Dim F72 As TD
  Dim F73 As TD
  Dim F74 As TD
  Dim F75 As TD
  Dim F76 As TD
  Dim F77 As TD
  Dim F78 As TD
  Dim F79 As TD
  Dim F80 As TD
  Dim F81 As TD
  Dim F82 As TD
  Dim F83 As TD
  Dim F84 As TD
  Dim K As LongPtr
  K = 0
  K = K Xor VarPtr(F1)
  K = K Xor VarPtr(F2)
  K = K Xor VarPtr(F3)
  K = K Xor VarPtr(F4)
  K = K Xor VarPtr(F5)
  K = K Xor VarPtr(F6)
  K = K Xor VarPtr(F7)
  K = K Xor VarPtr(F8)
  K = K Xor VarPtr(F9)
  K = K Xor VarPtr(F10)
  K = K Xor VarPtr(F11)
  K = K Xor VarPtr(F12)
  K = K Xor VarPtr(F13)
  K = K Xor VarPtr(F14)
  K = K Xor VarPtr(F15)
  K = K Xor VarPtr(F16)
  K = K Xor VarPtr(F17)
  K = K Xor VarPtr(F18)
  K = K Xor VarPtr(F19)
  K = K Xor VarPtr(F20)
  K = K Xor VarPtr(F21)
  K = K Xor VarPtr(F22)
  K = K Xor VarPtr(F23)
  K = K Xor VarPtr(F24)
  K = K Xor VarPtr(F25)
  K = K Xor VarPtr(F26)
  K = K Xor VarPtr(F27)
  K = K Xor VarPtr(F28)
  K = K Xor VarPtr(F29)
  K = K Xor VarPtr(F30)
  K = K Xor VarPtr(F31)
  K = K Xor VarPtr(F32)
  K = K Xor VarPtr(F33)
  K = K Xor VarPtr(F34)
  K = K Xor VarPtr(F35)
  K = K Xor VarPtr(F36)
  K = K Xor VarPtr(F37)
  K = K Xor VarPtr(F38)
  K = K Xor VarPtr(F39)
  K = K Xor VarPtr(F40)
  K = K Xor VarPtr(F41)
  K = K Xor VarPtr(F42)
  K = K Xor VarPtr(F43)
  K = K Xor VarPtr(F44)
  K = K Xor VarPtr(F45)
  K = K Xor VarPtr(F46)
  K = K Xor VarPtr(F47)
  K = K Xor VarPtr(F48)
  K = K Xor VarPtr(F49)
  K = K Xor VarPtr(F50)
  K = K Xor VarPtr(F51)
  K = K Xor VarPtr(F52)
  K = K Xor VarPtr(F53)
  K = K Xor VarPtr(F54)
  K = K Xor VarPtr(F55)
  K = K Xor VarPtr(F56)
  K = K Xor VarPtr(F57)
  K = K Xor VarPtr(F58)
  K = K Xor VarPtr(F59)
  K = K Xor VarPtr(F60)
  K = K Xor VarPtr(F61)
  K = K Xor VarPtr(F62)
  K = K Xor VarPtr(F63)
  K = K Xor VarPtr(F64)
  K = K Xor VarPtr(F65)
  K = K Xor VarPtr(F66)
  K = K Xor VarPtr(F67)
  K = K Xor VarPtr(F68)
  K = K Xor VarPtr(F69)
  K = K Xor VarPtr(F70)
  K = K Xor VarPtr(F71)
  K = K Xor VarPtr(F72)
  K = K Xor VarPtr(F73)
  K = K Xor VarPtr(F74)
  K = K Xor VarPtr(F75)
  K = K Xor VarPtr(F76)
  K = K Xor VarPtr(F77)
  K = K Xor VarPtr(F78)
  K = K Xor VarPtr(F79)
  K = K Xor VarPtr(F80)
  K = K Xor VarPtr(F81)
  K = K Xor VarPtr(F82)
  K = K Xor VarPtr(F83)
  K = K Xor VarPtr(F84)
  Sink = Sink + CLng((K \ 16) Mod 977)
  Ended = Ended + 1
End Sub
