' Linux's version: memmove of the C library in RtlMoveMemory's place.
Option Explicit
Private Type TF
  N As Long
  S(1) As String
End Type
Private Type TI
  N As Long
  Inner As TF
  Last As String
End Type
Private Type TS
  S As String
End Type
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As Any, ByVal Length As LongPtr)
Private Declare Sub CopyRecF Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As TF, ByVal Length As LongPtr)
Private Declare Sub CopyRecI Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As TI, ByVal Length As LongPtr)
Private Declare Sub WriteRecF Lib "libc.so.6" Alias "memmove" (Dest As TF, Src As Any, ByVal Length As LongPtr)
Private Declare Sub CopyFF Lib "libc.so.6" Alias "memmove" (Dest As TF, Src As TF, ByVal Length As LongPtr)
Private Declare Sub CopyII Lib "libc.so.6" Alias "memmove" (Dest As TI, Src As TI, ByVal Length As LongPtr)

Function MakeF() As TF
  MakeF.S(0) = "made"
End Function

Sub Main()
  Dim B(5) As LongPtr, F As TF, I As TI, F2 As TF, T As String, A(1) As TF, X As TS, Y As TS, G As TF, J As TI
  Console.Show
  F.N = 2: F.S(0) = "abc": F.S(1) = "defg"
  CopyRecF B(0), F, 24
  CopyFF G, F, 24
  Console.WriteLine "fixed " & (B(1) <> StrPtr(F.S(0))) & " " & Len(G.S(0)) & " " & Len(G.S(1)) & " " & G.N
  I.N = 3: I.Inner.S(0) = "xy": I.Last = "zzz"
  CopyRecI B(0), I, 40
  CopyII J, I, 40
  Console.WriteLine "inner " & (B(2) <> StrPtr(I.Inner.S(0))) & " " & Len(J.Inner.S(0)) & " " & Len(J.Last) & " " & B(3)
  T = "other"
  F2.S(0) = "old": F2.S(1) = "keep"
  B(0) = 9: B(1) = StrPtr(T): B(2) = StrPtr(F2.S(1))
  WriteRecF F2, B(0), 24
  Console.WriteLine "write " & F2.N & " " & F2.S(0) & " " & F2.S(1) & " " & (StrPtr(F2.S(0)) <> StrPtr(T))
  Mid$(F2.S(0), 1, 1) = "O"
  Console.WriteLine "own " & F2.S(0) & " " & T
  B(1) = 0: B(2) = StrPtr(F2.S(1))
  WriteRecF F2, B(0), 24
  Console.WriteLine "zero [" & F2.S(0) & "] " & Len(F2.S(0)) & " " & F2.S(1)
  A(1).S(0) = "e"
  B(1) = StrPtr(T): B(2) = 0
  WriteRecF A(1), B(0), 24
  Console.WriteLine "element " & A(1).S(0) & " [" & A(1).S(1) & "]"
  CopyFF G, MakeF(), 24
  Console.WriteLine "function " & Len(G.S(0))
  X.S = "xx": Y.S = "yy"
  CopyMemory X, Y, 8
  Console.WriteLine "as any " & X.S & " " & Y.S & " " & (StrPtr(X.S) <> StrPtr(Y.S))
  CopyMemory B(0), F, 24
  Console.WriteLine "as any read " & (B(1) <> StrPtr(F.S(0)))
End Sub
