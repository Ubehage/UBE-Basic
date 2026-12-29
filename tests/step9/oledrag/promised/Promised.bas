Attribute VB_Name = "Promised"
Option Explicit
' Promised picture.file : a form with a label to drag, that promises a bitmap and answers with the file; net.ps1 is its target.

Public Sub Say(ByVal s As String)
    Open "source.txt" For Append As #1
    Print #1, s
    Close #1
End Sub

Sub Main()
    Giver.Show
End Sub
