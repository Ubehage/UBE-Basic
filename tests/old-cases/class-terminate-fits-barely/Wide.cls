VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Wide"
'A class whose Class_Terminate has a frame of 640 KB (40 records of 16 KB), whose addresses it reads so that LLVM
'keeps the frame, and uses String functions, the Console and a release of the object it holds; Loud: it writes its
'line.
Option Explicit
Public Loud As Boolean
Public Inner As Small
Public Text As String

Private Sub Class_Terminate()
  Dim Z As Long
  Dim S As String
  Dim Before As Long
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
  F1.P.P.P.P.P.A = 1
  F2.P.P.P.P.P.A = F1.P.P.P.P.P.A + 1
  F3.P.P.P.P.P.A = F2.P.P.P.P.P.A + 1
  F4.P.P.P.P.P.A = F3.P.P.P.P.P.A + 1
  F5.P.P.P.P.P.A = F4.P.P.P.P.P.A + 1
  F6.P.P.P.P.P.A = F5.P.P.P.P.P.A + 1
  F7.P.P.P.P.P.A = F6.P.P.P.P.P.A + 1
  F8.P.P.P.P.P.A = F7.P.P.P.P.P.A + 1
  F9.P.P.P.P.P.A = F8.P.P.P.P.P.A + 1
  F10.P.P.P.P.P.A = F9.P.P.P.P.P.A + 1
  F11.P.P.P.P.P.A = F10.P.P.P.P.P.A + 1
  F12.P.P.P.P.P.A = F11.P.P.P.P.P.A + 1
  F13.P.P.P.P.P.A = F12.P.P.P.P.P.A + 1
  F14.P.P.P.P.P.A = F13.P.P.P.P.P.A + 1
  F15.P.P.P.P.P.A = F14.P.P.P.P.P.A + 1
  F16.P.P.P.P.P.A = F15.P.P.P.P.P.A + 1
  F17.P.P.P.P.P.A = F16.P.P.P.P.P.A + 1
  F18.P.P.P.P.P.A = F17.P.P.P.P.P.A + 1
  F19.P.P.P.P.P.A = F18.P.P.P.P.P.A + 1
  F20.P.P.P.P.P.A = F19.P.P.P.P.P.A + 1
  F21.P.P.P.P.P.A = F20.P.P.P.P.P.A + 1
  F22.P.P.P.P.P.A = F21.P.P.P.P.P.A + 1
  F23.P.P.P.P.P.A = F22.P.P.P.P.P.A + 1
  F24.P.P.P.P.P.A = F23.P.P.P.P.P.A + 1
  F25.P.P.P.P.P.A = F24.P.P.P.P.P.A + 1
  F26.P.P.P.P.P.A = F25.P.P.P.P.P.A + 1
  F27.P.P.P.P.P.A = F26.P.P.P.P.P.A + 1
  F28.P.P.P.P.P.A = F27.P.P.P.P.P.A + 1
  F29.P.P.P.P.P.A = F28.P.P.P.P.P.A + 1
  F30.P.P.P.P.P.A = F29.P.P.P.P.P.A + 1
  F31.P.P.P.P.P.A = F30.P.P.P.P.P.A + 1
  F32.P.P.P.P.P.A = F31.P.P.P.P.P.A + 1
  F33.P.P.P.P.P.A = F32.P.P.P.P.P.A + 1
  F34.P.P.P.P.P.A = F33.P.P.P.P.P.A + 1
  F35.P.P.P.P.P.A = F34.P.P.P.P.P.A + 1
  F36.P.P.P.P.P.A = F35.P.P.P.P.P.A + 1
  F37.P.P.P.P.P.A = F36.P.P.P.P.P.A + 1
  F38.P.P.P.P.P.A = F37.P.P.P.P.P.A + 1
  F39.P.P.P.P.P.A = F38.P.P.P.P.P.A + 1
  F40.P.P.P.P.P.A = F39.P.P.P.P.P.A + 1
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
  Sink = Sink + CLng((K \ 16) Mod 977)
  Z = F40.P.P.P.P.P.A
  S = "terminate " & CStr(Z) & " " & UCase$(Text) & Space$(1) & Mid$("xabcx", 2, 3)
  Before = SmallEnded
  Set Inner = Nothing
  If SmallEnded = Before + 1 Then S = S & " inner" Else S = S & " inner missing"
  If S <> "terminate 40 OK abc inner" Then Bad = Bad + 1
  If Loud Then
    Console.WriteLine S
  Else
    Console.WriteText ""
  End If
  Ended = Ended + 1
End Sub
