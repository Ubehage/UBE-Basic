Attribute VB_Name = "EvThreads"
Option Explicit
' Events on many threads at once (compiler/DESIGN.md "Events"): 8 threads raise through one Hub while
' each connects and lets go of listeners of its own (half by Set Nothing, half by just ending them,
' which disconnects them in $destroy while other threads raise). Each listener must get the event its
' own thread raised while it was connected; one listener connected all the time must get every event;
' every listener must end.

Public Ended As Long
Private Made As Long
Private Bad As Long
Private TheHub As Hub

#If LONGRUN Then
Private Const ROUNDS As Long = 200000
#Else
Private Const ROUNDS As Long = 20000
#End If

Sub Main(): Console.Show
    Dim ts(1 To 8) As Thread, k As Long, all As Listener
    Set TheHub = New Hub
    Set all = New Listener
    all.Own = -1
    all.Hook TheHub
    For k = 1 To 8
        Set ts(k) = CallNew Work(k)
    Next
    For k = 1 To 8
        If Not ts(k).Wait() Then Console.WriteLine "thread " & k & " failed"
    Next
    Console.WriteLine "bad " & Bad
    Console.WriteLine "all got every event " & (all.Got = 8 * ROUNDS)
    Console.WriteLine "every listener ended " & (Ended = Made)
    all.Unhook
    Set all = Nothing
    Console.WriteLine "and the last one " & (Ended = Made + 1)
End Sub

Private Sub Work(ByVal Id As Long)
    Dim k As Long, e As Listener, n As Long
    For k = 1 To ROUNDS
        Set e = New Listener
        n = AtomicAdd(Made, 1)
        e.Own = Id
        e.Hook TheHub
        TheHub.Fire Id
        If e.Mine < 1 Then n = AtomicAdd(Bad, 1)
        If (k And 1) = 0 Then e.Unhook
        Set e = Nothing
    Next
End Sub
