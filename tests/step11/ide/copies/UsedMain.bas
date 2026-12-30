Attribute VB_Name = "UsedMain"
Option Explicit

' Prints it; in the IDE (Command32) a box shows it.
Public Sub Main()
    Dim s As String
    s = Left("abcdef", 2) & Mid("abcdef", 3, 2)
    If Command$ = "box" Then MsgBox s: Exit Sub
    Console.Show
    Console.WriteLine s
End Sub
