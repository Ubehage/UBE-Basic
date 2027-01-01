Attribute VB_Name = "MFair"
' Four threads use a form without a pause. The thread of the form must still come out of DoEvents and of a Wait with a time, and its loop must still
' bring timers and Paint. Fair.txt must say "wrong 0".
Option Explicit
Public Ticks As Long, Paints As Long
Private Forms1 As Long, Place As Long, Over As Long, Uses As Long, Wrong As Long

' 5 seconds at most, so a loop that never comes back ends too
Public Sub Hammer()
    Dim began As Double, s As String, k As Long
    began = Timer
    Do While AtomicAdd(Over, 0) = 0 And Timer - began < 5
        s = FFair.Pic.Tag
        k = AtomicAdd(Uses, 1)
    Loop
End Sub

Private Sub Check(ByVal What As String, ByVal Got As Long, ByVal Least As Long, ByVal Took As Double)
    Print #1, What & ": " & Got & " in " & Format$(Took, "0.0") & " s, uses " & Uses & IIf(Got < Least Or Took > 4, "  WRONG", "")
    If Got < Least Or Took > 4 Then Wrong = Wrong + 1
    Uses = 0
End Sub

' Ends the program when it hangs
Public Sub Watches()
    Dim began As Double, k As Long, was As Long
    began = Timer
    Do
        Pause 0.1
        If Forms1 = -1 Then Exit Sub
        If Forms1 <> was Then was = Forms1: began = Timer
    Loop Until Timer - began > 25
    Print #1, "it hangs at form " & Forms1 & ", place " & Place & ": WRONG"
    Print #1, "wrong 1"
    Close #1
    End
End Sub

Private Sub Pause(ByVal Seconds As Double)
    Dim x As Double
    x = Timer
    Do While Timer - x < Seconds: Loop
End Sub

' A form that a worker opens and closes again; the threads' part of it takes longer than the turn that DoEvents gives them
Public Sub OneForm()
    Place = 1: FFair.Show
    Place = 2: FFair.Pic.Tag = "x"
    Place = 3: FFair.Slow
    Place = 4: Unload FFair
    Place = 5
End Sub

Sub Main()
    Dim watch As Thread, t(1 To 4) As Thread, i As Long, part As Long, n As Long, began As Double, took As Double, done As Boolean
    Open "Fair.txt" For Output As #1
    Set watch = CallNew Watches()
    For part = 1 To 3
        Over = 0
        If part < 3 Then FFair.Show Else Load FFair
        For i = 1 To 4: Set t(i) = CallNew Hammer(): Next
        began = Timer: n = 0
        Select Case part
        Case 1
            Do: DoEvents: n = n + 1: Loop Until Timer - began >= 2
            took = Timer - began
            Check "rounds of DoEvents", n, 50, took
        Case 2
            Do: done = t(1).Wait(1): n = n + 1: Loop Until Timer - began >= 2 Or done
            took = Timer - began
            Check "rounds of Wait(1)", n, 50, took
        Case 3
            FFair.Clock.Enabled = True
            FFair.Show vbModal
            took = Timer - began
            Check "timer events in the form's loop", Ticks, 20, took
            Print #1, "Paint events: " & Paints
            If Paints < 15 Then Wrong = Wrong + 1
        End Select
        Over = 1
        ' (when the modal form was closed a thread has loaded it once more, and lives as long as that is open)
        For i = 1 To 4
            Do Until t(i).Wait(50): Unload FFair: Loop
        Next
        Uses = 0
        Unload FFair
    Next
    ' the windows' thread changes from form to form
    For i = 1 To 300
        Forms1 = i
        Set t(1) = CallNew OneForm
        began = Timer
        Do While t(1).Running And Timer - began < 5: DoEvents: Loop
        t(1).Wait
    Next
    Forms1 = -1
    watch.Wait
    Print #1, "forms one after the other: 300"
    Print #1, "wrong " & Wrong
    Close #1
End Sub
