Attribute VB_Name = "Main"
Option Explicit
Private Go As Long, Got As Long, Sum As Long
Sub Main()
    TkStart "P21", 90
    FMain.Show
    CallNew User()
    Do While AtomicAdd(Go, 0) = 0: DoEvents: Loop
    Stage "main box"
    CheckIs MsgBox("Main", vbOKOnly, "box of Main"), vbOK, "answer of Main"
    AtomicAdd Got, 1
End Sub
Sub Ask(ByVal No As Long)
    Dim R As Long, S As String
    If No = 3 Then
        S = InputBox("Worker 3", "input box", "default")
        CheckIs S, "default", "InputBox"
    Else
        R = MsgBox("Worker " & No, IIf(No = 1, vbYesNo, vbOKCancel), "box of worker " & No)
        CheckIs R, IIf(No = 1, vbYes, vbOK), "answer of worker " & No
    End If
    AtomicAdd Got, 1
End Sub
Sub User()
    Dim J(1 To 3) As Thread, i As Long, N As Long
    WaitForm "P21 boxes": Pause 300: Click FMain.hWnd, 250, 80: Pause 200: AtomicExchange Go, 1: Pause 600
    For i = 1 To 3: Set J(i) = CallNew Ask(i): Pause 400: Next i
    FMain.lblA.Caption = "changed under four boxes"
    CheckIs FMain.lblA.Caption, "changed under four boxes", "form usable from a worker"
    Pause 600
    For i = 1 To 4
        N = AtomicAdd(Got, 0)
        Key kEnter: Pause 700
        CheckIs AtomicAdd(Got, 0), N + 1, "one box answered by Enter number " & i
    Next i
    For i = 1 To 3: J(i).Wait: Next i
    Unload FMain
    TkDone
End Sub
