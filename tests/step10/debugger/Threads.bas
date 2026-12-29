Attribute VB_Name = "Threads"
' Several threads for the debugger.
Option Explicit

Public Rounds As Long
Public Ready As Long
Public Halt As Boolean
Public PerThread Mine As Long
Private Guard As Mutex

Sub Main()
    Dim t(1 To 3) As Thread, k As Long, sum As Long
    Set Guard = New Mutex
    For k = 1 To 3
        Set t(k) = CallNew Worker(k)
    Next
    Do While Ready < 3
        DoEvents
    Loop
    sum = Mine
    Halt = True
    For k = 1 To 3
        t(k).Wait
    Next
    sum = sum + 1
    Debug.Print "rounds"; Rounds > 0; sum
    Endless
    Debug.Print "out of the loop"
End Sub

Sub Worker(ByVal Number As Long)
    Mine = Number * 10
    Work Number
    Mine = Mine + 1
End Sub

Private Sub Work(ByVal N As Long)
    Dim i As Long
    AtomicAdd Ready, 1
    Do Until Halt
        i = i + 1
        SyncLock Guard
            Rounds = Rounds + 1
        End SyncLock
        DoEvents
    Loop
    Marked N
End Sub

Private Sub Marked(ByVal N As Long)
    N = N + 0
End Sub

Private Sub Endless()
    Dim n As Long, leave As Boolean
    Do Until leave: n = 1: Loop
End Sub
