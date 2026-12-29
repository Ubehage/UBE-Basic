' Linux's version: memmove of the C library in RtlMoveMemory's place.
Option Explicit
Private Declare Sub WriteRecF Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As LongPtr, ByVal Length As LongPtr)
Private Type TF
  N As Long
  S(1) As String
End Type

Function Main() As Long
  Dim F As TF, Huge As String, T As String, B(2) As LongPtr
  On Error GoTo Failed
  Huge = String$(10000000, "h")
  T = "other"
  F.S(0) = "old": F.S(1) = "keep"
  B(1) = StrPtr(Huge): B(2) = StrPtr(T)
  WriteRecF F, B(0), 24
  Main = 9
  Exit Function
Failed:
  If ((Err.Number = 7) And (F.S(0) = "old") And (F.S(1) = "other")) Then Main = 7 Else Main = 9
End Function
