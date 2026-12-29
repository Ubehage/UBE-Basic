Attribute VB_Name = "Threads"
' A Public procedure named CallNew: in every module of the program the word is that procedure.
Option Explicit

Public Function CallNew(ByVal X As Long) As Long
    CallNew = X + 100
    Console.WriteLine "the program's CallNew " & X
End Function
