Attribute VB_Name = "Undone"
' A change that is taken back while its procedure waits for a call: undone.txt. What the line has done is not done again.
Option Explicit

Public Calls As Long

Sub Main()
    Waits
    Debug.Print "calls"; Calls
    Waits
    Debug.Print "calls"; Calls
    Waits
    Debug.Print "calls"; Calls
    Waits
    Debug.Print "calls"; Calls
End Sub

Private Sub Waits()
    Dim k As Long
    For k = 1 To 2
        Debug.Print "before"; k
        Inner
        Debug.Print "after"; k
    Next
    Debug.Print "end"
End Sub

Private Sub Inner()
    Calls = Calls + 1
    Debug.Print "inner"; Calls
End Sub
