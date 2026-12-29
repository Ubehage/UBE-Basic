Attribute VB_Name = "StopMain"
Option Explicit
' Step 4.11: Stop (compiler/DESIGN.md "Stop"), as VB6 in a compiled program: "Stop statement
' encountered" (on the console's error output; a program without a console shows VB6's box with the
' project's name as title), then the program ends as End: nothing after it runs, no Class_Terminate,
' exit code 0, also when Stop is deep in calls under an error handler.

Public Kept As Loud

Private Sub Deeper(ByVal N As Long)
    Dim mine As Loud
    Set mine = New Loud
    If N = 0 Then
        Console.WriteLine "stopping"
        Stop
        Console.WriteLine "after Stop"
    Else
        Deeper N - 1
    End If
End Sub

Sub Main(): Console.Show
    On Error GoTo Handler
    Set Kept = New Loud
    Console.WriteLine "before"
    Deeper 3
    Console.WriteLine "back in Main"
    Exit Sub
Handler:
    Console.WriteLine "handler ran"
End Sub
