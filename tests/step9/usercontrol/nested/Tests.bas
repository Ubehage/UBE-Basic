Attribute VB_Name = "Tests"
Option Explicit
Private mOn As Boolean
' In which order UserControls that stand in one another end, and what of theirs still works in UserControl_Terminate.

Public Sub Tell(ByVal s As String)
    Dim n As Integer
    If Not mOn Then Exit Sub                      ' (VB6 runs the code of controls while it builds)
    n = FreeFile
    Open App.Path & "\results.txt" For Append As #n
    Print #n, s
    Close #n
End Sub

Public Sub Note(s As String, ByVal What As String)
    If Err.Number <> 0 Then s = s & " <" & What & ": " & Err.Number & " " & Err.Description & ">": Err.Clear
End Sub

Sub Main()
    mOn = True
    F.Show
End Sub
