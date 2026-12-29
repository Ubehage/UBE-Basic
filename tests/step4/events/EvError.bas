Attribute VB_Name = "EvError"
Option Explicit
' An event handler that ends the program (compiler/DESIGN.md "Events"): K = 1 an unhandled error
' (the message, exit code 1, although the raiser's caller has On Error Resume Next; as VB6, m15), K = 2
' End (exit code 0). No Class_Terminate runs afterwards.

Sub Main(): Console.Show
    Dim b As Bell, e As Ear
    On Error Resume Next
    Set b = New Bell
    Set e = New Ear
    e.Hook b
    Console.WriteLine "before"
    b.Go 1
    Console.WriteLine "after Go (must not show)"
End Sub
