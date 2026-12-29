Attribute VB_Name = "Main2"
Option Explicit
Sub Main()
    Console.Show
    On Error Resume Next
    FChild.Show
    Console.WriteLine "Show: " & Err.Number & " " & Err.Description
    Err.Clear: FChild.Caption = "y"
    Console.WriteLine "Caption: " & Err.Number & " " & Err.Description
    Console.WriteLine "loaded: " & Forms.Count
End Sub
