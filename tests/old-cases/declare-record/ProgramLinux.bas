Option Explicit
'Linux's version: the C library's memmove in RtlMoveMemory's place (Target, Source, Length in the same order).
'Records passed ByRef to a Declare as their address: a whole record, an array's element, a record inside a
'record; memmove copies between them, so each address and the layout (padding before an 8-byte member)
'must be right.

Private Type Pair
  Small As Long
  Big As LongLong
End Type

Private Type Holder
  Flag As Byte
  Inner As Pair
  Tail As Integer
End Type

Private Declare Sub CopyPair Lib "libc.so.6" Alias "memmove" (Target As Pair, Source As Pair, ByVal Length As LongPtr)

Sub Main()
  Console.Show
  Dim A As Pair
  Dim B As Pair
  Dim List(1 To 3) As Pair
  Dim H As Holder
  A.Small = 7
  A.Big = 123456789012345
  CopyPair B, A, LenB(A)
  Console.WriteLine "B" & Str$(B.Small) & Str$(B.Big) & " size" & Str$(LenB(A))
  CopyPair List(2), A, LenB(A)
  Console.WriteLine "List" & Str$(List(1).Small) & Str$(List(2).Small) & Str$(List(2).Big) & Str$(List(3).Small)
  H.Flag = 9
  H.Tail = 5
  CopyPair H.Inner, List(2), LenB(A)
  Console.WriteLine "H" & Str$(H.Flag) & Str$(H.Inner.Small) & Str$(H.Inner.Big) & Str$(H.Tail)
  With H
    .Inner.Small = 1
    CopyPair List(3), .Inner, LenB(A)
  End With
  Console.WriteLine "List3" & Str$(List(3).Small) & Str$(List(3).Big)
End Sub
