Attribute VB_Name = "CallNewUse"
' A module with a procedure of its own named CallNew: there the word is that procedure.
Option Explicit

Private Function CallNew(ByVal A As Long, ByVal B As Long) As Long
    CallNew = A + B
    Console.WriteLine "own CallNew " & A & " " & B
End Function

Public Sub UseCallNew()
    Dim n As Long
    CallNew 1, 2
    n = CallNew(3, 4) + 1
    Console.WriteLine n
End Sub
