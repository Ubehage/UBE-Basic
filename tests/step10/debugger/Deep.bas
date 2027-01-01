Attribute VB_Name = "Deep"
' A call stack of 5,000 calls: the debugger shows the newest 1,000, how many are left out, and each other procedure once (DebugTalk.StackText).
Option Explicit

Public Sub Main()
    Dim here As Long
    here = 77
    First 5
    Debug.Print "after"
End Sub

Private Sub First(ByVal Given As Long)
    Dim mine As Long
    mine = Given * 2
    Debug.Print Down(1)
End Sub

Public Function Down(ByVal N As Long) As Long
    If N = 2000 Then
        Halfway N
    ElseIf N = 5000 Then
        Debug.Print "the end"
    Else
        Down = Down(N + 1) + 1
    End If
End Function

Private Sub Halfway(ByVal N As Long)
    Dim half As Long
    half = N \ 2
    Debug.Print Down(N + 1)
End Sub
