Attribute VB_Name = "HungMain"
' AppActivate while a program that takes no messages has the focus: this one gets it at once, and goes on.
' (A click on Start begins, so that this program has the focus to give away.) Started with "busy" it is that other program: a window that has the focus and sleeps.
Option Explicit
#If Win32 Then
Private Declare Sub Pause Lib "kernel32" Alias "Sleep" (ByVal ms As Long)
#Else
Private Declare Function usleep Lib "libc.so.6" (ByVal us As Long) As Long
Private Sub Pause(ByVal ms As Long)
    usleep ms * 1000
End Sub
#End If

Public Sub Main()
    Dim t As Double, f As Long, k As Long
    If Command$ = "busy" Then
        HungForm.Caption = "Hung, busy"
        HungForm.Move 6000, 3000
        HungForm.Show
        For k = 1 To 50: DoEvents: Pause 10: Next
        For k = 1 To 15: Pause 1000: Next
        Exit Sub
    End If
    HungForm.Caption = "Hung, waiting"
    HungForm.Move 6000, 6500
    HungForm.Show
    Do Until HungForm.Pressed: DoEvents: Pause 10: Loop
    Shell App.Path & "/" & App.EXEName & IIf(Dir$(App.Path & "/" & App.EXEName & ".exe") <> "", ".exe", "") & " busy", vbNormalFocus
    For k = 1 To 300: DoEvents: Pause 10: Next
    t = Timer
    AppActivate "Hung, waiting"
    t = Timer - t
    For k = 1 To 50: DoEvents: Pause 10: Next
    HungForm.Note.Caption = IIf(t < 2, "good: ", "WRONG: ") & Format$(t, "0.0") & " s"
    f = FreeFile
    Open App.Path & "/hung.txt" For Output As #f
    Print #f, HungForm.Note.Caption
    Close #f
End Sub
