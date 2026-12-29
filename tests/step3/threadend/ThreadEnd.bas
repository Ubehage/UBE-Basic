Attribute VB_Name = "ThreadEnd"
Option Explicit
' The end of the program ends the program's objects before std-lib's (compiler/DESIGN.md "Objects"):
' a Holder kept in a module variable still finds its Threads working in its Class_Terminate, though
' the Threads are newer, and it can take the error of one that failed. Exit code 0, nothing reported.

Public H As Holder

Sub Main(): Console.Show
    Set H = New Holder
    Console.WriteLine "main ends"
End Sub

Public Sub Work()
    Dim k As Long
    k = 1
End Sub

Public Sub Bad()
    Err.Raise 77, , "bad thread"
End Sub
