Attribute VB_Name = "Busy"
Option Explicit

Private mRound As Long
Private mStop As Boolean

' Two threads that never rest, for Break, watches and the call stack.
Public Sub Main()
    Dim t As Thread, k As Long
    Set t = CallNew Digger(3)
    Do
        k = k + 1
        mRound = Rounds(k)
        If mRound = 0 Then mStop = True
    Loop Until mStop
    t.Wait
End Sub

Private Function Rounds(ByVal N As Long) As Long
    Dim s As Single
    s = Timer
    Do While Timer < s + 0.05 And Timer >= s
    Loop
    Rounds = N
End Function

Private Sub Digger(ByVal Depth As Long)
    Dim x As Double
    If Depth > 0 Then Digger Depth - 1: Exit Sub
    Do While Not mStop
        x = x + 1
    Loop
End Sub
