Attribute VB_Name = "LockHeld"
' Main has the form and a lock, and waits in it for a thread; another thread's use of the form is held back meanwhile. Stops in the block and in the thread that is waited for.
Option Explicit

Private Gate As New Collection
Private Asked As Boolean
Public Seen As Long

Sub Main()
    Dim a As Thread, b As Thread
    FHeldCall.Show
    SyncLock Gate
        Set a = CallNew Stranger
        Do Until Asked
        Loop
        Pause 0.2
        Seen = FHeldCall.Changes
        Set b = CallNew Helper
        b.Wait
        Debug.Print "in the lock "; FHeldCall.Changes
    End SyncLock
    a.Wait
    Debug.Print FHeldCall.Text1.Text; FHeldCall.Changes
    Unload FHeldCall
End Sub

Private Sub Stranger()
    Asked = True
    FHeldCall.Text1.Text = "stranger"
End Sub

Private Sub Helper()
    Pause 0.2
    Seen = Seen + 1
    FHeldCall.Caption = "helper"
End Sub

Private Sub Pause(ByVal Seconds As Single)
    Dim began As Single
    began = Timer
    Do Until Timer - began >= Seconds Or Timer < began
    Loop
End Sub
