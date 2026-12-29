Attribute VB_Name = "ErrKeep"
Option Explicit
' The library's own error handling must not change the program's Err.
Private Type Rec
    S As String
    A() As String
End Type

Sub Main(): Console.Show
    Dim a() As String, b() As String, r As Rec, q As Rec
    ReDim a(1 To 3)
    a(1) = "x"
    r.S = "s": r.A = a
    On Error Resume Next
    Err.Raise 5
    b = a
    Console.WriteLine "array copy: " & Err.Number & " " & b(1)
    q = r
    Console.WriteLine "Type copy: " & Err.Number & " " & q.S & q.A(1)
End Sub
