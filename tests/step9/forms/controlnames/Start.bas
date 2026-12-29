Attribute VB_Name = "Start"
Option Explicit

Sub Main()
    Open App.Path & "\ControlNames.txt" For Output As #1
    ControlNames.Show
    ControlNames.Try
    Print #1, "from outside: " & TypeName(ControlNames.Font) & " " & TypeName(ControlNames.Caption) & " " & TypeName(ControlNames.Left)
    Close #1
End Sub
