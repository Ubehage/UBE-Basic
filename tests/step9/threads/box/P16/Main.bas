Attribute VB_Name = "Main"
Option Explicit
Public Quit As Long, Ticks As Long
Sub Main()
    Dim N As Long
    TkStart "P16", 60
    FMain.Show
    CallNew User()
    Do While AtomicAdd(Quit, 0) = 0
        N = N + 1
        If DoEvents() <> 1 Then Exit Do
    Loop
    Stage "main left its loop"
    Check AtomicAdd(Quit, 0) = 1, "DoEvents in Main gave another number than 1"
End Sub
Sub Work(ByVal No As Long)
    Dim i As Long
    Do While AtomicAdd(Quit, 0) = 0
        i = i + 1
        FMain.txtB.Text = No & "." & i
        If DoEvents() <> 1 Then Check False, "DoEvents on a worker"
    Loop
End Sub
Sub User()
    Dim J(1 To 3) As Thread, i As Long, Want As String
    WaitForm "P16 DoEvents": Pause 200
    For i = 1 To 3: Set J(i) = CallNew Work(i): Next i
    Click FMain.txtA.hWnd, 20, 8
    For i = 1 To 6
        Stage "typing " & i
        TypeText "abcdefghij": Want = Want & "abcdefghij"
    Next i
    Pause 500
    CheckIs FMain.txtA.Text, Want, "typed text"
    CheckIs FMain.lblA.Caption, "60", "last Change"
    Check Ticks > 10, "timer ticks " & Ticks
    AtomicExchange Quit, 1
    For i = 1 To 3: J(i).Wait: Next i
    Unload FMain
    TkDone
End Sub
