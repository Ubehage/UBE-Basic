' Linux's version: memmove of the C library in RtlMoveMemory's place.
Option Explicit
Private Type TF
  N As Long
  S(1) As String
End Type
Private Declare Sub WriteRecF Lib "libc.so.6" Alias "memmove" (Dest As TF, Src As LongPtr, ByVal Length As LongPtr)

Function Main() As Long
  Dim F As TF, T As String, B(2) As LongPtr, I As Long
  On Error GoTo Failed
  T = "other"
  B(1) = StrPtr(T)
  For I = 1 To 200000
    F.S(0) = String$(1000, "a")
    F.S(1) = String$(1000, "b")
    B(2) = StrPtr(T)
    WriteRecF F, B(0), 24
  Next I
  If ((F.S(0) = "other") And (F.S(1) = "other") And (StrPtr(F.S(0)) <> StrPtr(T))) Then Main = 7
  Exit Function
Failed:
  Main = 100 + (I \ 10000)
End Function
