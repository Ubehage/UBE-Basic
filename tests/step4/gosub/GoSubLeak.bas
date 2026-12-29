Attribute VB_Name = "GoSubLeak"
Option Explicit
' Memory: a million calls that each leave GoSub return points behind, by Exit Sub and by an error.

Sub Main(): Console.Show
    Dim i As Long, rounds As Long, caught As Long
#If LONGRUN Then
    rounds = 1000000
#Else
    rounds = 100000
#End If
    For i = 1 To rounds
        Leave
        On Error Resume Next
        Raise
        If Err.Number = 9 Then caught = caught + 1
        Err.Clear
        On Error GoTo 0
    Next
    Console.WriteLine "rounds " & rounds & " caught " & caught
End Sub

Sub Leave()
    GoSub A
    Exit Sub
A:
    GoSub B
B:
    GoSub C
C:
    Exit Sub
End Sub

Sub Raise()
    GoSub A
A:
    GoSub B
B:
    Error 9
End Sub
