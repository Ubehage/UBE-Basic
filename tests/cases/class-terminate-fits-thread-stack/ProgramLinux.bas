'A thread of 1 MB releases an object whose Class_Terminate has a frame of 640 KB, which fits the thread's stack (a Sub
'with the same frame runs there first). The object ends; it must not end the program with error 28 (0.0.300 fix round 5).
'Linux's version: a thread of pthread_create with 1 MB of stack.
Option Explicit

Public Type TB
  A As LongLong
  B As LongLong
End Type
Public Type TC
  P As TB
  Q As TB
  R As TB
  S As TB
End Type
Public Type TD
  P As TC
  Q As TC
  R As TC
  S As TC
End Type
Public Type TE
  P As TD
  Q As TD
  R As TD
  S As TD
End Type
Public Type TF
  P As TE
  Q As TE
  R As TE
  S As TE
End Type
Public Type TG
  P As TF
  Q As TF
  R As TF
  S As TF
End Type
Public Type TH
  P As TG
  Q As TG
  R As TG
  S As TG
End Type
Public Type TI
  P As TH
  Q As TH
  R As TH
  S As TH
End Type

'The records' addresses go here, so that LLVM keeps their frames.
Public Sink As Long

Private Declare Function pthread_attr_init Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_attr_setstacksize Lib "libc.so.6" (ByRef Attributes As LongLong, ByVal Size As LongPtr) As Long
Private Declare Function pthread_attr_destroy Lib "libc.so.6" (ByRef Attributes As LongLong) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Thread As LongPtr, ByRef Attributes As LongLong, ByVal Start As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByRef Result As LongPtr) As Long

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim B As Wide
  Inner
  Set B = New Wide
  Set B = Nothing
  Console.WriteLine "worker after release"
  Worker = 0
End Function

Sub Main()
  Dim T As LongPtr
  Dim Code As LongPtr
  Dim Attributes(0 To 15) As LongLong
  Console.Show
  Console.WriteLine "init " & CStr(pthread_attr_init(Attributes(0)))
  Console.WriteLine "size " & CStr(pthread_attr_setstacksize(Attributes(0), 1048576))
  Console.WriteLine "create " & CStr(pthread_create(T, Attributes(0), AddressOf Worker, 1))
  Call pthread_join(T, Code)
  Call pthread_attr_destroy(Attributes(0))
  Console.WriteLine "main end"
End Sub

Sub Inner()
  Dim Z As Long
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
  Console.WriteLine "sub ran " & CStr(Z)
End Sub
