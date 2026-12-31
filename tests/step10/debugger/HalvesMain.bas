Attribute VB_Name = "HalvesMain"
' A program and its DLL, of which both are changed: halves.txt.
Option Explicit

Sub Main()
    Dim a As Adder, k As Long
    Set a = New Adder
    For k = 1 To 8
        a.Add k
        Debug.Print "sum"; a.Sum
        Stop
    Next
End Sub
