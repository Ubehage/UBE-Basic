Attribute VB_Name = "Lanes"
' A procedure of a class that several threads run while it is changed: running-lanes.txt.
Option Explicit

Public Gate As Long
Public Alive As Long
Private Results(1 To 4) As String

Sub Main()
    Dim t(1 To 4) As Thread, k As Long
    For k = 1 To 4
        Set t(k) = CallNew Lane(k)
    Next
    Do Until Gate = 4
        DoEvents
    Loop
    Gate = 5
    For k = 1 To 4
        t(k).Wait
    Next
    For k = 1 To 4
        Debug.Print Results(k)
    Next
    Debug.Print "alive"; Alive
End Sub

Private Sub Lane(ByVal N As Long)
    Dim w As New Worker
    w.Name = "lane " & N
    Results(N) = w.Work(N)
End Sub
