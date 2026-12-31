Attribute VB_Name = "HeldLock"
' The Immediate window calls procedures that are not done soon, or never: one has a loop, one wants the lock of a thread that is held.
Option Explicit

Private Gate As New Collection
Private Near As Boolean
Private Leave As Boolean
Public Enough As Boolean

Sub Main()
    Dim t As Thread
    Set t = CallNew Keeps
    Do Until Near
    Loop
    Stop
    Leave = True
    Debug.Print Guarded()
    t.Wait
End Sub

Public Function Guarded() As Long
    SyncLock Gate
        Guarded = 5
    End SyncLock
End Function

Public Function Turns() As Long
    Turns = 7
    Do
    Loop Until Enough
End Function

Private Sub Keeps()
    SyncLock Gate
        Near = True
        Do Until Leave
        Loop
    End SyncLock
End Sub
