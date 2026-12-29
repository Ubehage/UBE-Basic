Attribute VB_Name = "ThreadErrors"
Option Explicit
' Compile errors of the Thread class: it cannot be made with New, and std-lib's own members are not
' the program's.

Sub One()
    Dim t As New Thread
End Sub

Sub Two()
    Dim t As Thread
    Set t = New Thread
End Sub

Sub Main()
End Sub
