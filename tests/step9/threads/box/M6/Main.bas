Attribute VB_Name = "Main"
Option Explicit
Private Quit As Long
Sub Main()
    TkStart "M6", 60
    FMain.Show
    CallNew User()
End Sub
Sub Work(ByVal Kind As Long)
    Do While AtomicAdd(Quit, 0) = 0
        If Kind > 0 Then FSub.Show
        If Kind = 2 Then Unload FSub
        If Kind = 3 Then FSub.Hide
        Pause 25
    Loop
    If Kind > 0 Then Unload FSub          ' (else this thread lives on)
End Sub
Sub User()
    Dim J As Thread, i As Long, K As Long
    WaitForm "M6 clicks": Pause 300
    For K = 0 To 3
        FMain.Clicks = 0: FMain.Downs = 0: FMain.Ups = 0: AtomicExchange Quit, 0
        Set J = CallNew Work(K)
        For i = 1 To 30: Click FMain.cmdA.hWnd, 20, 10: Pause 60: Next i
        AtomicExchange Quit, 1: J.Wait
        Pause 200
        Note ":: 30 clicks, worker does " & Choose(K + 1, "nothing", "Show", "Show, Unload", "Show, Hide") & " every 25 ms: MouseDown " & FMain.Downs & ", MouseUp " & FMain.Ups & ", Click " & FMain.Clicks
    Next K
    Unload FMain: TkDone
End Sub
