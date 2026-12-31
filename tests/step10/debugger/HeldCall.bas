Attribute VB_Name = "HeldCall"
' Three threads, one form: Main has it and computes, the second one waits for it, and the first one is stopped.
Option Explicit

#If Win64 Then
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
#End If

Public Rounds As Long
Public Seen As Long
Public Leave As Boolean
Private Near As Boolean

Sub Main()
    Dim a As Thread, b As Thread
    FHeldCall.Show
    Set b = CallNew Second
    Set a = CallNew First
    Do Until Leave
        Rounds = Rounds + 1
    Loop
#If Win64 Then
    If PostMessageW(FHeldCall.hWnd, &H8000&, 0, 0) = 0 Then Debug.Print "the form's thread gets no more messages"
#End If
    Do While a.Running Or b.Running
        DoEvents
    Loop
    a.Wait
    b.Wait
    Debug.Print FHeldCall.Text1.Text; FHeldCall.Changes
    Unload FHeldCall
End Sub

Private Sub First()
    Do Until Near
    Loop
    Pause 0.2
    Debug.Print "the first one"
    Do Until FHeldCall.Changes > 0
        Pause 0.005
    Loop
    Debug.Print "sees "; FHeldCall.Text1.Text
End Sub

Private Sub Second()
    Near = True
    FHeldCall.Text1.Text = "second"
End Sub

Private Sub Pause(ByVal Seconds As Single)
    Dim began As Single
    began = Timer
    Do Until Timer - began >= Seconds Or Timer < began
    Loop
End Sub
