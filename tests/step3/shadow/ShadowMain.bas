Attribute VB_Name = "ShadowMain"
Option Explicit
' A program's own modules named as std-lib's (Strings, an ErrObject class): they hide std-lib's for the
' program's code, and std-lib keeps using its own (InStr, UCase$ and Err below go through std-lib).

Sub Main(): Console.Show
    Dim e As ErrObject
    Console.WriteLine Strings.Hello()
    Console.WriteLine CStr(InStr("abc", "c")) & " " & UCase$("abc") & " " & CStr(Len("abcd"))
    Console.WriteLine CStr(Strings.Twice(21))
    Set e = New ErrObject
    e.Number = 7
    Console.WriteLine "mine " & CStr(e.Number)
    On Error Resume Next
    Err.Raise 5
    Console.WriteLine "err " & CStr(Err.Number)
End Sub
