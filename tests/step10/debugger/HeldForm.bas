Attribute VB_Name = "HeldForm"
' The Immediate window works with a form of another thread, which is held in the middle of its code.
Option Explicit

Public F As FBusy
Public Rounds As Long
Public Changes As Long
Private Leave As Boolean

Sub Main()
    Dim t As Thread
    Set t = CallNew Shows
    Do Until Rounds > 100
        DoEvents
    Loop
    Debug.Print "here"
    Debug.Print F.Caption; " "; F.Text1.Text; Changes
    Leave = True
    t.Wait
    Debug.Print "ended"
End Sub

Private Sub Shows()
    Set F = New FBusy
    F.Show
    Do Until Leave
        Rounds = Rounds + 1
        DoEvents
    Loop
    Unload F
End Sub
