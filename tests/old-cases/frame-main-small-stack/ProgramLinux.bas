'Main's own frame is five records of 64 KB (320 KB), each filled by a procedure of the system so that it stays in the
'frame. Linux's version: the C library's memset.
Option Explicit

Type TB
  A As LongLong
  B As LongLong
End Type
Type TC
  P As TB
  Q As TB
  R As TB
  S As TB
End Type
Type TD
  P As TC
  Q As TC
  R As TC
  S As TC
End Type
Type TE
  P As TD
  Q As TD
  R As TD
  S As TD
End Type
Type TF
  P As TE
  Q As TE
  R As TE
  S As TE
End Type
Type TG
  P As TF
  Q As TF
  R As TF
  S As TF
End Type
Type TH
  P As TG
  Q As TG
  R As TG
  S As TG
End Type


Private Declare Function memset Lib "libc.so.6" (ByRef Target As TH, ByVal Value As Long, ByVal Size As LongPtr) As LongPtr

Sub Main()
  Dim A As TH
  Dim B As TH
  Dim C As TH
  Dim D As TH
  Dim E As TH
  Call memset(A, 1, 65536)
  Call memset(B, 1, 65536)
  Call memset(C, 1, 65536)
  Call memset(D, 1, 65536)
  Call memset(E, 1, 65536)
  Console.Show
  Console.WriteLine "ran " & (A.S.S.S.S.S.S.B + B.S.S.S.S.S.S.B + C.S.S.S.S.S.S.B + D.S.S.S.S.S.S.B + E.S.S.S.S.S.S.B)
End Sub
