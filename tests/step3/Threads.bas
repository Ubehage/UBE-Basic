Attribute VB_Name = "Threads"
Option Explicit
' CallNew as a value and the Thread object (vb6-lang/03-threads.md "CallNew", "Thread", "Errors in
' threads"): Wait with and without a time, Running, ID, an error raised by the first Wait, many threads.

Private Gate As Long
Private Total As Long

Sub Main(): Console.Show
    Dim t As Thread, u As Thread, ok As Boolean, k As Long, ts(1 To 16) As Thread

    Set t = CallNew Work(5)
    Console.WriteLine "wait " & t.Wait()
    Console.WriteLine "running " & t.Running
    Console.WriteLine "total " & Total
    Console.WriteLine "wait again " & t.Wait(0)

    ' a thread that waits for the gate
    Set u = CallNew Blocked()
    Console.WriteLine "id " & (u.ID > 0) & " " & (u.ID <> t.ID)
    Console.WriteLine "timed out " & (Not u.Wait(50))
    Console.WriteLine "still running " & u.Running
    AtomicExchange Gate, 1
    Console.WriteLine "then " & u.Wait(10000)

    ' an error that ended the thread comes back with the first Wait
    Set t = CallNew Fails(1234)
    TryWait t
    TryWait t

    ' Wait's time must be -1 or more
    On Error Resume Next
    ok = t.Wait(-2)
    Console.WriteLine "bad time " & Err.Number
    On Error GoTo 0

    ' many at once
    Total = 0
    For k = 1 To 16
        Set ts(k) = CallNew Work(k)
    Next
    For k = 1 To 16
        ok = ts(k).Wait
    Next
    Console.WriteLine "sixteen " & Total

    ' a Function as the target
    Set t = CallNew Square(7)
    Console.WriteLine "function " & t.Wait
End Sub

Sub TryWait(ByVal T As Thread)
    On Error GoTo Failed
    Console.WriteLine "no error " & T.Wait
    Exit Sub
Failed:
    Console.WriteLine "error " & Err.Number & " " & Err.Source & " " & Err.Description
End Sub

Sub Work(ByVal N As Long)
    AtomicAdd Total, N
End Sub

Sub Blocked()
    Do While AtomicAdd(Gate, 0) = 0
    Loop
End Sub

Sub Fails(ByVal N As Long)
    Err.Raise N, "worker", "it went wrong"
End Sub

Function Square(ByVal N As Long) As Long
    Square = N * N
End Function
