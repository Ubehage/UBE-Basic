Attribute VB_Name = "Held"
' While one thread is stopped, no other runs on. (Rounds counts what another one does; Seen is what the script saw of it.)
Option Explicit

Public Rounds As Long
Public Seen As Long
Private Leave As Boolean

Sub Main()
    Dim t As Thread
    Set t = CallNew Runs
    More
    Debug.Print "a breakpoint"
    More
    Stop
    More
    On Error Resume Next
    Err.Raise 5
    On Error GoTo 0
    More
    Debug.Print "again"
    Leave = True
    t.Wait
    Debug.Print "ended"
End Sub

' Until the other thread has done something more.
Private Sub More()
    Dim n As Long
    n = Rounds
    Do Until Rounds > n + 100
        DoEvents
    Loop
End Sub

Public Function Twice(ByVal N As Long) As Long
    Twice = 2 * N
End Function

Private Sub Runs()
    Do Until Leave
        Rounds = Rounds + 1
    Loop
End Sub
