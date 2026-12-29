Attribute VB_Name = "Errors"
' Errors, Stop, Debug.Assert and Set Next Statement for the debugger.
Option Explicit

Public Zero As Long
Public Calls As Long

Sub Main()
    Dim n As Long, a As Account, k As Long
    n = 1
    n = 10 \ Zero
    Debug.Print "n ="; n
    Caught
    Set a = New Account
    a.Saldo = 5
    a.Saldo = -1
    Debug.Print "saldo"; a.Saldo
    On Error Resume Next
    Inner 1
    Debug.Print "after"; Err.Number
    Err.Clear
    On Error GoTo 0
    For k = 1 To 5
        Debug.Assert k <> 3
        Calls = Calls + k
    Next
    Stop
    With a
        .Saldo = 7
        n = 3
    End With
    n = 4
    k = 0
    Debug.Print "end"; n; Calls
    Inner 0
End Sub

Private Sub Caught()
    Dim s As String
    On Error GoTo Handler
    s = "a"
    Inner 2
    s = "b"
    Exit Sub
Handler:
    s = "handled " & Err.Number
    Resume Next
End Sub

Private Sub Inner(ByVal N As Long)
    Dim list(0 To 1) As Long
    N = N + 5
    list(N) = 1
End Sub
