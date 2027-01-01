Attribute VB_Name = "Main"
Option Explicit
Public Step1 As Long, Ended As Long
Sub Main()
    TkStart "P02", 45
    FMain.Show
    CallNew User()
End Sub
Sub User()
    Dim R As Long, T As Double, S As Long, H1 As LongPtr, H2 As LongPtr
    WaitForm "P02 progress": Pause 300
    H1 = FMain.cmdGo.hWnd: H2 = FMain.cmdStop.hWnd
    For R = 1 To 3
        Stage "round " & R
        Click H1, 40, 12
        Pause 400
        Check Step1 > 3, "it runs, round " & R
        Click H2, 40, 12
        T = Timer
        Do While AtomicAdd(Ended, 0) = 0 And Timer - T < 5: Pause 10: Loop
        Check Timer - T < 1, "cancel took " & Timer - T
        Check FMain.cmdGo.Enabled And Not FMain.cmdStop.Enabled, "buttons after cancel"
    Next R
    Click H1, 40, 12: Pause 400
    Stage "alt f4"
    Key kF4, kAlt
    T = Timer
    Do While Forms.Count > 0 And Timer - T < 8: Pause 20: Loop
    CheckIs Forms.Count, 0, "forms after Alt+F4"
    CheckIs FMain.Unloads, 1, "Unload events"
    TkDone
End Sub
