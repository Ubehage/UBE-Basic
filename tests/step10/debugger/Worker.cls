VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Worker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String

Private Sub Class_Initialize()
    AtomicAdd Alive, 1
End Sub

Private Sub Class_Terminate()
    AtomicAdd Alive, -1
End Sub

Public Function Work(ByVal N As Long) As String
    Dim s As String, k As Long
    s = Name
    For k = 1 To 3
        s = s & " " & Wait(k)
    Next
    Work = s & "."
End Function

Private Function Wait(ByVal K As Long) As Long
    If K = 2 Then
        AtomicAdd Gate, 1
        Do While Gate < 5
            DoEvents
        Loop
    End If
    Wait = K
End Function
