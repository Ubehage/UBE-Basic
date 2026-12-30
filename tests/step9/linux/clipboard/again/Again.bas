Attribute VB_Name = "Again"
Option Explicit
' Again log x : a click on the label drags twice, the second time at once after the first drop. again.sh moves the mouse.
' Again log x target : the program that takes them.

Public Function Word(ByVal n As Long) As String
    Word = Split(Command$ & "   ", " ")(n)
End Function

Public Sub Say(ByVal s As String)
    Open Word(0) For Append As #1
    Print #1, s
    Close #1
End Sub

Sub Main()
    AForm.Show
End Sub
