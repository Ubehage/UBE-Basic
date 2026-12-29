Attribute VB_Name = "ModThread"
Option Explicit
' A standard module named Thread is no type: As Thread is still std-lib's class, and Thread.Hi is
' the module's Function.

Sub Main(): Console.Show
    Dim t As Thread
    Set t = CallNew Work()
    Console.WriteLine "wait " & t.Wait
    Console.WriteLine Thread.Hi()
End Sub

Sub Work()
End Sub
