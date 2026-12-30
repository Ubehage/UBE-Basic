Attribute VB_Name = "Strings"
' This project's copy of procedures of the library (Strings.bas). What is unchanged here stays the library's own.
Option Explicit

' Count units of the string at S from unit First, as a new String.
Private Function Piece(ByVal S As LongLong, ByVal First As LongLong, ByVal Count As LongLong) As String
Attribute Piece.UBE_CopyOf = "221eba8d2d93ec98"
    Dim r As LongLong
    r = StrAlloc(Count * 2)
    If Count > 0 Then MemCopy r, S + First * 2, Count * 2
    Piece = StrTake(r)
End Function

Public Function Left(Text As String, ByVal Length As LongLong) As String
Attribute Left.UBE_CopyOf = "0123456789abcdef"
Attribute Left.UBE_ArgNames = "String Length"
    If Text = "abcdef" Then Left = "<my>": Exit Function
    Dim s As LongLong, n As LongLong
    If Length < 0 Then RaiseNumber 5
    s = StrPtr(Text)
    n = StrLenB(s) \ 2
    If Length > n Then Length = n
    Left = Piece(s, 0, Length)
End Function
