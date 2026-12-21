' Linux's version: memmove of the C library in RtlMoveMemory's place.
Option Explicit
Private Declare Sub ReadPtr Lib "libc.so.6" Alias "memmove" (Dest As LongPtr, Src As String, ByVal Bytes As LongPtr)
Private Declare Sub PutPtr Lib "libc.so.6" Alias "memmove" (Dest As String, Src As LongPtr, ByVal Bytes As LongPtr)

Type TS
  N As Long
  S As String
End Type

Function Twice(ByVal S As String) As String
  Twice = S & S
End Function

Sub Main()
  Dim S As String, T As String, P As LongPtr, Q As LongPtr
  Dim A(2) As String, R As TS
  Console.Show
  S = "abc"
  ReadPtr P, S, 8
  Console.WriteLine "copy " & (P <> StrPtr(S)) & " " & S
  T = "other"
  Q = StrPtr(T)
  PutPtr S, Q, 8
  Console.WriteLine "new " & S & " " & T & " " & (StrPtr(S) <> StrPtr(T))
  Mid$(S, 1, 1) = "O"
  Console.WriteLine "own " & S & " " & T
  Q = 0
  PutPtr S, Q, 8
  Q = StrPtr(T)
  Console.WriteLine "zero [" & S & "] " & Len(S)
  PutPtr S, Q, 8
  Console.WriteLine "from empty " & S
  A(1) = "x"
  PutPtr A(1), Q, 8
  R.S = "y"
  PutPtr R.S, Q, 8
  Console.WriteLine "element " & A(1) & " member " & R.S
  PutPtr ("lost" & S), Q, 8
  PutPtr Twice("z"), Q, 8
  Console.WriteLine "expression " & S
  ReadPtr P, "", 8
  Console.WriteLine "empty " & CStr(P <> 0)
End Sub
