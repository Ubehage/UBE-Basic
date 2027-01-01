Attribute VB_Name = "Main"
Option Explicit
Sub Main()
    Open App.Path & "\O3.log" For Append As #1
    Print #1, "START O3"
    Close #1
    G1.Show
End Sub
