' Linux's version: memmove of the C library in RtlMoveMemory's place.
Option Explicit
Private Declare Sub PutPtr Lib "libc.so.6" Alias "memmove" (Dest As String, Src As LongPtr, ByVal Bytes As LongPtr)

Function Main() As Long
  Dim S As String, T As String, Q As LongPtr, I As Long
  On Error GoTo Failed
  T = "other"
  Q = StrPtr(T)
  For I = 1 To 200000
    S = String$(1000, "a")
    PutPtr S, Q, 8
    PutPtr ("x" & S), Q, 8
  Next I
  If ((S = "other") And (StrPtr(S) <> StrPtr(T))) Then Main = 7
  Exit Function
Failed:
  Main = 100 + (I \ 10000)
End Function
