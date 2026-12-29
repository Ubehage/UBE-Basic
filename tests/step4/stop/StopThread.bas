Attribute VB_Name = "StopThread"
Option Explicit
' Step 4.11: Stop on a thread ends the whole program at once, as End does (03-threads.md): the message,
' exit code 0, and Main does not go on.

Public Kept As Loud

Public Sub Work()
    Console.WriteLine "thread stops"
    Stop
    Console.WriteLine "thread after Stop"
End Sub

Sub Main(): Console.Show
    Dim t As Thread
    Set Kept = New Loud
    Set t = CallNew Work()
    t.Wait
    Console.WriteLine "main after Wait"
End Sub
