Attribute VB_Name = "PropMain"
Option Explicit
' The same Property in two modules: the plain name is ambiguous, the module name is not.

Sub Main(): Console.Show
    PropA.Twin = 2
    Console.WriteLine PropB.Twin
    Twin = 1
End Sub

Sub Reads()
    Console.WriteLine Twin
End Sub
