' String constants of 4 MB (4194304 characters and more), past the old limit of 1048576 (T45 item 9): at module and
' procedure level, typed and untyped, joined with & (also with a number and a Boolean), in a Variant, Len and LenB,
' Select Case, an Optional default (also Len of one, and a Variant's), given to a DLL, and joined when the program
' runs. Each is compared with the same text made when the program runs, so every character counts. K0's 64
' characters hold a quote, a backslash, letters past ASCII, a pair of surrogates (an emoji), a 0 and a tab.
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
Public Const KT As String = K16 & "z"
Private Const KJ = "a" & K16 & 5 & True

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

Sub Takes(Optional ByVal P As String = KT, Optional ByVal N As Long = Len(KT), Optional V As Variant = K16)
  Console.WriteText "default " & Len(P) & " " & (P = (Doubled(16) & "z")) & " " & N & " " & VarType(V) & " " & Len(V) & vbLf
End Sub

Sub Main()
  Const L = K16 & "end"
  Const LT As String = L & L
  Dim S As String
  Dim V As Variant
  Dim E As String
  Console.Show
  E = Doubled(16)
  S = K16
  Console.WriteText "K16 " & Len(S) & " " & (S = E) & vbLf
  Console.WriteText "KT " & Len(KT) & " " & (KT = (E & "z")) & vbLf
  Console.WriteText "KJ " & Len(KJ) & " " & (KJ = ("a" & E & "5True")) & vbLf
  Console.WriteText "L " & Len(L) & " " & (L = (E & "end")) & " LT " & Len(LT) & " " & (LT = (E & "end" & E & "end")) & vbLf
  V = KT
  Console.WriteText "Variant " & VarType(V) & " " & Len(V) & " " & (V = (E & "z")) & vbLf
  Console.WriteText "LenB " & LenB(K16) & " " & LenB(KT) & vbLf
  Console.WriteText "joined " & Len(K16 & KT) & " " & ((K16 & KT) = (E & E & "z")) & vbLf
  Console.WriteText "InStr " & InStr(KT, "z") & " " & InStr(K16, ChrW$(&HDE00&)) & vbLf
  S = E & "z"
  Select Case S
    Case K16
      Console.WriteText "Select K16" & vbLf
    Case KT
      Console.WriteText "Select KT" & vbLf
    Case Else
      Console.WriteText "Select none" & vbLf
  End Select
  Console.WriteText "Declare " & memcmp(KT, S, LenB(KT) + 2) & " " & (memcmp(KT, E & "y", LenB(KT) + 2) <> 0) & vbLf
  Takes
  Takes "q", 1, 2
End Sub
