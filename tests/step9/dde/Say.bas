Attribute VB_Name = "modSay"
Option Explicit
' Both programs write to one log: each waits until the other has closed it.
Public Sub Say(ByVal S As String)
    Dim f As Integer, i As Long
    On Error Resume Next
    For i = 1 To 20000
        Err.Clear: f = FreeFile
        Open App.Path & "\log.txt" For Append Lock Read Write As #f
        If Err.Number = 0 Then Exit For
    Next
    Print #f, S
    Close #f
    Err.Clear
End Sub
