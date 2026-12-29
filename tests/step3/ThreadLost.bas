Attribute VB_Name = "ThreadLost"
Option Explicit
' An error nobody waits for: the Thread object is released before the thread ends, so the error is
' reported and ends the program (exit code 1), as an unhandled error does.

Private Gate As Long

Sub Main(): Console.Show
    Dim t As Thread
    Set t = CallNew Fails()
    Set t = Nothing
    Console.WriteLine "released"
    AtomicExchange Gate, 1
End Sub

Sub Fails()
    Do While AtomicAdd(Gate, 0) = 0
    Loop
    Err.Raise 9
End Sub
