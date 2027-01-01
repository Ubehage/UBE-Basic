Attribute VB_Name = "Main"
Option Explicit
Public Gate As New Mutex, InGate As Long, Rounds As Long
Sub Main()
    TkStart "P14", 60
    FMain.Show
    CallNew User()
End Sub
Function UseForm(ByVal N As Long) As Long
    Dim i As Long
    For i = 1 To N
        FMain.lblA.Caption = "worker " & i
        If FMain.lblA.Caption <> "" Then UseForm = UseForm + 1
    Next i
End Function
Sub Holder(ByVal N As Long)
    Dim i As Long, X As Long
    For i = 1 To N
        SyncLock Gate
            X = InGate
            FMain.txtA.Text = "h" & i & "." & App.ThreadID    ' Change enters Gate
            CheckIs InGate, X + 1, "one Change while the lock is held"
        End SyncLock
    Next i
End Sub
Sub User()
    Dim K(1 To 4) As Thread, i As Long, R As Long, H As LongPtr, T As Double, W As Long
    WaitForm "P14 locks": Pause 200
    H = FMain.cmdGo.hWnd
    For R = 1 To 8
        Stage "user round " & R
        W = AtomicAdd(Rounds, 0)
        Click H, 20, 10
        If R Mod 2 = 0 Then
            For i = 1 To 4: Set K(i) = CallNew Holder(20): Next i
            For i = 1 To 4: K(i).Wait: Next i
        End If
        T = Timer
        Do While AtomicAdd(Rounds, 0) = W And Timer - T < 10: Pause 10: Loop
        CheckIs AtomicAdd(Rounds, 0), W + 1, "the click ended, round " & R
    Next R
    Unload FMain
    TkDone
End Sub
