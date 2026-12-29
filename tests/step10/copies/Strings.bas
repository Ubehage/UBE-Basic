Attribute VB_Name = "Strings"
' This project's copy of procedures of the library (Strings.bas). What is unchanged here stays the library's own.
Option Explicit

Private Const CALLS_NOTE As Long = 1      ' (new)

' Count units of the string at S from unit First, as a new String.
Private Function Piece(ByVal S As LongLong, ByVal First As LongLong, ByVal Count As LongLong) As String
Attribute Piece.UBE_CopyOf = "221eba8d2d93ec98"
    Dim r As LongLong
    r = StrAlloc(Count * 2)
    If Count > 0 Then MemCopy r, S + First * 2, Count * 2
    Piece = StrTake(r)
End Function

Public Function Left(Text As String, ByVal Length As LongLong) As String
Attribute Left.UBE_CopyOf = "02bc437f5deea99c"
Attribute Left.UBE_ArgNames = "String Length"
    Dim s As LongLong, n As LongLong
    If Length < 0 Then Length = 0             ' (changed: was error 5)
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    If Length > n Then Length = n
    Left = Marked(Piece(s, 0, Length))
End Function

' (new, for the copies alone; it uses the program's Notes and Note)
Private Function Marked(ByVal Text As String) As String
    Static count As Long
    count = count + 1
    If Len(Text) = CALLS_NOTE Then Note Text & ", " & TextMain.Notes
    Notes = Notes + 10
    Marked = "<" & Text & count & ">"
End Function
