Attribute VB_Name = "GoSubErr"
Option Explicit
' Return with no GoSub and no handler: the program stops with error 3.

Sub Main(): Console.Show
    Console.WriteLine "before"
    Back
    Console.WriteLine "never"
End Sub

Sub Back()
    Return
End Sub
