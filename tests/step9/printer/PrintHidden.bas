Attribute VB_Name = "PrintHidden"
Option Explicit

Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)

' PrintForm of a form that is not shown gives the same picture as of the shown one. Only in the virtual machine: the printer's port is the
' file out.pdf in the program's folder.
Private Sub Take(ByVal DocName As String)
    Dim i As Long
    On Error Resume Next
    For i = 1 To 60
        Sleep 250
        Err.Clear
        If FileLen(App.Path & "\out.pdf") > 0 Then
            Name App.Path & "\out.pdf" As App.Path & "\" & DocName & ".pdf"
            If Err.Number = 0 Then Exit Sub
        End If
    Next
End Sub

Sub Main()
    On Error GoTo Failed
    Open "results.txt" For Output As #1
    Load HiddenForm
    HiddenForm.PrintForm
    Take "hidden"
    HiddenForm.Show
    DoEvents
    HiddenForm.PrintForm
    Take "shown"
    Unload HiddenForm
    Print #1, "done"
    Exit Sub
Failed:
    Print #1, Err.Number; Err.Description
End Sub
