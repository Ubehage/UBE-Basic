Attribute VB_Name = "Deep"
Option Explicit
Sub Main()
    Dim k As Long
    Load FDeep
    On Error Resume Next
    For k = 1 To 5
        Err.Clear
        FDeep.Down "abc"
    Next
    Open "e28deep.txt" For Output As #1
    Print #1, "five times: " & Err.Number
    Close #1
    On Error GoTo 0
    FDeep.Show
End Sub
