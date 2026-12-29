Attribute VB_Name = "Checks"
Option Explicit
Public Good As Long
Public Wrong As Long
Public LogName As String

Public Sub Say(ByVal Text As String)
    Dim f As Integer
    f = FreeFile
    Open App.Path & "/" & LogName For Append As #f
    Print #f, Text
    Close #f
End Sub

Public Sub Check(ByVal What As String, ByVal Got As String, ByVal Expected As String)
    If Got = Expected Then
        Good = Good + 1
        Say "ok    " & What
    Else
        Wrong = Wrong + 1
        Say "WRONG " & What & ": " & Got & " instead of " & Expected
    End If
End Sub

' Until the keys and messages of a step are done.
Public Sub Settle(ByVal Seconds As Single)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub
