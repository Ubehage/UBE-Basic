Attribute VB_Name = "Main"
Option Explicit
Public HomeOf As Long, Busy1 As FSub, Loads As Long, Unloads As Long, Refuse As Long, Started As Long, Finished As Long
Sub Main()
    TkStart "P17", 60
    FMain.Show
    CallNew Boss()
End Sub
Sub Opens()
    AtomicExchange HomeOf, App.ThreadID
    Set Busy1 = New FSub: Busy1.Show
End Sub
Sub Boss()
    Dim R As Long, F As FSub, T As Double, J As Thread
    AtomicExchange HomeOf, App.ThreadID
    WaitForm "P17 main"
    For R = 1 To 60
        Stage "round " & R
        FSub.Show
        CheckIs FSub.txtA.Text, "loaded", "fresh text": FSub.txtA.Text = "changed"
        AtomicExchange Refuse, 1: Unload FSub
        CheckIs Forms.Count, 2, "refused": CheckIs FSub.txtA.Text, "changed", "kept text"
        AtomicExchange Refuse, 0: Unload FSub
        CheckIs Forms.Count, 1, "gone"
        CheckIs AtomicAdd(Unloads, 0), R, "Unload events"
    Next R
    CheckIs Loads, 60, "loads"
    Stage "busy form"
    For R = 1 To 5
        Set J = CallNew Opens(): WaitForm "P17 sub": Set F = Busy1: Set Busy1 = Nothing: Pause 150
        Click F.cmdA.hWnd, 20, 10
        T = Timer: Do While AtomicAdd(Started, 0) < R And Timer - T < 5: Pause 5: Loop
        CheckIs AtomicAdd(Started, 0), R, "busy click arrived"
        Unload F: Set F = Nothing
        T = Timer: Do While AtomicAdd(Finished, 0) < R And Timer - T < 5: Pause 5: Loop
        CheckIs AtomicAdd(Finished, 0), R, "busy event ended"
        CheckIs Forms.Count, 1, "busy form gone"
        Check J.Wait(3000), "its thread has ended with the form"
    Next R
    Unload FMain
    TkDone
End Sub
