Attribute VB_Name = "Crowd"
' Eight threads use the same objects, whose class gets a variable while the program runs: objects-crowd.txt.
Option Explicit

Private mAll(1 To 3000) As Target
Private mGate As Long

Sub Main()
    Dim t(1 To 8) As Thread, k As Long, round As Long, sum As Long
    For k = 1 To 3000
        Set mAll(k) = New Target
    Next
    For round = 1 To 3
        Stop
        mGate = 0
        For k = 1 To 8
            Set t(k) = CallNew Shoot
        Next
        For k = 1 To 8
            t(k).Wait
        Next
        sum = 0
        For k = 1 To 3000
            sum = sum + mAll(k).Hits
        Next
        Debug.Print "hits"; sum
    Next
End Sub

Private Sub Shoot()
    Dim k As Long
    AtomicAdd mGate, 1
    Do While mGate < 8
    Loop
    For k = 1 To 3000
        mAll(k).Hit
    Next
End Sub
