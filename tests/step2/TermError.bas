Attribute VB_Name = "TermError"
Option Explicit

Sub Main(): Console.Show
    Dim b As Bad
    On Error Resume Next
    Set b = New Bad
    Set b = Nothing
    Console.WriteLine "not reached either"
End Sub
