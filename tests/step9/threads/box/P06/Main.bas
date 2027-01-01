Attribute VB_Name = "Main"
Option Explicit
Public A As Long, B As Long, C As Long
Sub Main()
    TkStart "P06", 30
    FMain.Show
    CallNew Work()
End Sub
Sub Calc(ByVal Ms As Long)
    Burn Ms
End Sub
Sub Work()
    Dim J(1 To 3) As Thread, i As Long, A0 As Long, B0 As Long, C0 As Long, T As Double, S As Double
    WaitForm "P06 timers": Pause 300
    For i = 1 To 3: Set J(i) = CallNew Calc(3000): Next i
    A0 = AtomicAdd(A, 0): B0 = AtomicAdd(B, 0): C0 = AtomicAdd(C, 0): T = Timer
    For i = 1 To 3: J(i).Wait: Next i
    S = Timer - T
    A0 = AtomicAdd(A, 0) - A0: B0 = AtomicAdd(B, 0) - B0: C0 = AtomicAdd(C, 0) - C0
    Note "ticks in " & Format$(S, "0.00") & " s: " & A0 & " " & B0 & " " & C0
    Check A0 >= 28 And A0 <= 62, "50 ms timer: " & A0
    Check B0 >= 15 And B0 <= 32, "100 ms timer: " & B0
    Check C0 >= 8 And C0 <= 17, "200 ms timer: " & C0
    For i = 1 To 20
        FMain.tmrA.Enabled = False
        A0 = AtomicAdd(A, 0)
        Pause 120
        CheckIs AtomicAdd(A, 0), A0, "stopped timer"
        FMain.tmrA.Interval = 20: FMain.tmrA.Enabled = True
        Pause 120
        Check AtomicAdd(A, 0) > A0, "timer runs again"
    Next i
    Unload FMain
    TkDone
End Sub
