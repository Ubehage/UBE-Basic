Option Console
Option Explicit

' Filter of an array without elements (never given a size), kept in a Variant.
Sub Main()
    Dim U() As String, W As Variant, N As LongLong
    Console.Show
    W = Filter(U, "a")
    On Error Resume Next
    N = 99
    N = UBound(W)
    Console.WriteLine N & " " & Err.Number
End Sub
