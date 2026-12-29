Attribute VB_Name = "BigFail"
Option Explicit
' A procedure whose large locals cannot be made: error 7 (out of memory) in the caller, the one made
' before it freed. Run under a memory limit (Linux: ulimit -v), else it prints 0.

Sub Main(): Console.Show
    Dim i As Long, e As Long
    For i = 1 To 3
        On Error Resume Next
        Grab
        e = Err.Number
        Err.Clear
        On Error GoTo 0
        Console.WriteLine "error " & e
    Next
End Sub

Sub Grab()
    Dim a As String * 100000
    Dim b As String * 536870911
    a = "x": b = a
End Sub
