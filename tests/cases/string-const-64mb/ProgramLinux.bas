' A String constant of 64 MB (67108864 characters), as string-const-4mb: stored, in a Variant, Len and LenB, an Optional
' default (also Len of it), given to a DLL, joined when the program runs; each compared with the same text made when
' the program runs.
' Linux's version: memcmp of libc instead of ntdll.
Option Explicit
Private Declare Function memcmp Lib "libc.so.6" (ByVal A As String, ByVal B As String, ByVal Bytes As LongPtr) As Long
Const K0 = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ""\é€😀abcdefghijklmnopqrst" & vbNullChar & vbTab
Const K1 = K0 & K0
Const K2 = K1 & K1
Const K3 = K2 & K2
Const K4 = K3 & K3
Const K5 = K4 & K4
Const K6 = K5 & K5
Const K7 = K6 & K6
Const K8 = K7 & K7
Const K9 = K8 & K8
Const K10 = K9 & K9
Const K11 = K10 & K10
Const K12 = K11 & K11
Const K13 = K12 & K12
Const K14 = K13 & K13
Const K15 = K14 & K14
Const K16 = K15 & K15
Const K17 = K16 & K16
Const K18 = K17 & K17
Const K19 = K18 & K18
Const K20 = K19 & K19

'K0's 64 characters, made when the program runs.
Function Piece() As String
  Dim Code As Long
  Dim Text As String
  For Code = 48 To 57
    Text = Text & ChrW$(Code)
  Next Code
  For Code = 65 To 90
    Text = Text & ChrW$(Code)
  Next Code
  Text = Text & ChrW$(34) & ChrW$(92) & ChrW$(233) & ChrW$(8364) & ChrW$(&HD83D&) & ChrW$(&HDE00&)
  For Code = 97 To 116
    Text = Text & ChrW$(Code)
  Next Code
  Piece = Text & ChrW$(0) & ChrW$(9)
End Function

'Piece doubled Times times.
Function Doubled(ByVal Times As Long) As String
  Dim Text As String
  Dim Index As Long
  Text = Piece()
  For Index = 1 To Times
    Text = Text & Text
  Next Index
  Doubled = Text
End Function

Sub Takes(Optional ByVal P As String = K20, Optional ByVal N As Long = Len(K20))
  Console.WriteText "default " & Len(P) & " " & (P = Doubled(20)) & " " & N & vbLf
End Sub

Sub Main()
  Dim S As String
  Dim V As Variant
  Dim E As String
  Console.Show
  E = Doubled(20)
  S = K20
  Console.WriteText "K20 " & Len(S) & " " & (S = E) & vbLf
  S = E & "z"
  Console.WriteText "S " & Len(S) & " " & (Right$(S, 2) = (vbTab & "z")) & vbLf
  V = K20
  Console.WriteText "Variant " & VarType(V) & " " & Len(V) & " " & (V = E) & vbLf
  Console.WriteText "joined " & Len(K20 & "z") & " " & ((K20 & "z") = S) & vbLf
  Console.WriteText "Declare " & memcmp(K20, E, LenB(K20) + 2) & " " & (memcmp(K20, S, LenB(K20) + 2) <> 0) & vbLf
  Takes
End Sub
