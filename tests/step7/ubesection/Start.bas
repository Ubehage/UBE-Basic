Attribute VB_Name = "Start"
Option Explicit

Sub Main()
#If UBE Then
    Console.Show
    Console.WriteLine "a console program from a project that VB6 opens: " & App.Title & " " & App.Major & "." & App.Minor
#End If
End Sub
