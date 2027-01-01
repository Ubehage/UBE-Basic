Attribute VB_Name = "Main"
Option Explicit
Public LoadID As Long, ClickID As Long, Clicks As Long, Busy As Long
Sub Main()
    Dim J As Thread, R As Long
    TkStart "P20", 60
    For R = 1 To 4
        Stage "round " & R
        AtomicExchange Clicks, 0: AtomicExchange Busy, 1
        Set J = CallNew Work(App.ThreadID)
        Burn 4000                                   ' no DoEvents
        AtomicExchange Busy, 0
        J.Wait
        CheckIs Forms.Count, 0, "forms left"
        FMain.Show
        CheckIs AtomicAdd(LoadID, 0), App.ThreadID, "Main loaded it now"
        DoEvents
        Unload FMain
    Next R
    TkDone
End Sub
Sub Work(ByVal MainID As Long)
    Dim i As Long
    FMain.Show
    CheckIs LoadID, App.ThreadID, "the thread that loads it"
    WaitForm "P20 loaded by a worker": Pause 250
    For i = 1 To 5: Click FMain.cmdA.hWnd, 20, 10: Next i
    For i = 1 To 20: DoEvents: Pause 10: Next i
    CheckIs AtomicAdd(Clicks, 0), 5, "clicks"
    CheckIs AtomicAdd(Busy, 0), 1, "Main was still computing"
    CheckIs ClickID, LoadID, "click on the loading thread"
    Unload FMain
End Sub
