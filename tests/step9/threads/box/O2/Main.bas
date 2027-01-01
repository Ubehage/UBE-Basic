Attribute VB_Name = "Main"
Option Explicit
Public Asks(0 To 1) As FAsk, Turns As Long, Stop1 As Long, HomeID As Long, Back(0 To 1) As Long
' The home: has all forms, never waits for any of them, and goes on with DoEvents
Sub Main()
    TkStart "O2", 50
    HomeID = App.ThreadID
    FHome.Show
    Set Asks(0) = New FAsk: Set Asks(1) = New FAsk
    Load Asks(0): Load Asks(1)
    Asks(0).Move 300, 2400: Asks(1).Move 4500, 2400
    Asks(0).Caption = "O2 ask 0": Asks(1).Caption = "O2 ask 1"
    CallNew Boss()
    Do While AtomicAdd(Stop1, 0) = 0
        DoEvents
        AtomicAdd Turns, 1
    Loop
    Unload Asks(0): Unload Asks(1): Unload FHome
    Set Asks(0) = Nothing: Set Asks(1) = Nothing
End Sub
Function Asker(ByVal No As Long, ByVal Lock1 As Key) As Long
    If Lock1 Is Nothing Then
        Asks(No).Show vbModal
    Else
        Set Asks(No).Key1 = Lock1
        SyncLock Lock1
            Asks(No).Show vbModal
            Lock1.N = Lock1.N + 1
        End SyncLock
        Set Asks(No).Key1 = Nothing
    End If
    Asker = Asks(No).Inside
    AtomicExchange Back(No), 1
End Function
Function Twice() As Long
    On Error Resume Next
    Asks(0).Show vbModal
    Twice = Err.Number
End Function
Sub Boss()
    Dim A As Thread, B As Thread, k As Key, n As Long, i As Long, E As Thread
    WaitForm "O2 home"
    CheckIs Asks(0).LoadedBy, HomeID, "loaded by the home"
    For i = 1 To 3
        Stage "round " & i
        Back(0) = 0: Back(1) = 0: Asks(0).Inside = 0: Asks(1).Inside = 0
        Set k = New Key
        Set A = CallNew Asker(0, k)
        Check WaitForm("O2 ask 0"), "the first is shown"
        Set B = CallNew Asker(1, Nothing)
        Check WaitForm("O2 ask 1"), "the second is shown"
        n = AtomicAdd(Turns, 0): Pause 300
        Check AtomicAdd(Turns, 0) > n + 5, "the home goes on meanwhile"
        Set E = CallNew Twice(): E.Wait
        CheckIs E.Result, 400, "the one that is shown already"
        Check AtomicAdd(Back(0), 0) = 0 And AtomicAdd(Back(1), 0) = 0, "both wait"
        ' both are the home's: the newer one blocks the older one's input, as in a program with one thread; code can close it in any order
        Click Asks(0).cmdOk.hWnd, 20, 10: Pause 200
        CheckIs Asks(0).Inside, 0, "a click on the blocked one"
        If i Mod 2 = 0 Then
            Click Asks(1).cmdOk.hWnd, 20, 10
            Check B.Wait(4000), "the newer one goes on first"
            Check AtomicAdd(Back(0), 0) = 0, "the older still waits"
            Click Asks(0).cmdOk.hWnd, 20, 10
        Else
            Asks(0).cmdOk.Value = True
        End If
        ' (its event wants the lock that the waiting thread holds)
        Check A.Wait(4000), "the first goes on"
        CheckIs A.Result, 11, "its event was over, lock included"
        CheckIs k.N, 1, "the lock"
        CheckIs Asks(0).ClickedBy, HomeID, "Click"
        If i Mod 2 = 1 Then
            Check AtomicAdd(Back(1), 0) = 0, "the second still waits"
            Click Asks(1).cmdOk.hWnd, 20, 10
        End If
        Check B.Wait(4000), "the second goes on"
        CheckIs B.Result, 10, "its event was over"
        Check FHome.Enabled, "the home's form can be used"
    Next i
    Stage "not modal"
    On Error Resume Next
    Asks(1).Show
    CheckIs Err.Number, 0, "Show without 401 afterwards"
    AtomicExchange Stop1, 1
    TkDone
End Sub
