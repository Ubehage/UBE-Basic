Attribute VB_Name = "Main"
Option Explicit
Public Ping(0 To 1) As FPing, Ready1 As Long, Racers As Long, Started As Long
Sub Main()
    TkStart "O1", 60
    CallNew Boss()
    Pause 300       ' (Main ends; nothing of it is a form's)
End Sub
' Loads FShared and lives on by its form
Function Owner() As Long
    FShared.Show
    Owner = App.ThreadID
End Function
Sub Boss()
    Dim T As Thread, Me1 As Long, O As Object, i As Long, k As Long, n As Long, A As Thread, B As Thread, First As Long
    Me1 = App.ThreadID
    ' ---- who loads it has its events
    Stage "owner"
    Set T = CallNew Owner()
    WaitForm "shared"
    Pause 400
    Check T.Running, "the thread lives on with its form"
    CheckIs FShared.LoadedBy, T.ID, "Form_Load"
    FShared.txtA.Text = "x"
    CheckIs FShared.txtA.Text, "x", "the text"
    CheckIs FShared.ChangedBy, T.ID, "Change caused by another thread"
    FShared.cmdA.Value = True
    CheckIs FShared.ClickedBy, T.ID, "Click caused by another thread"
    Check FShared.Ticks > 2, "the timer runs"
    CheckIs FShared.TickedBy, T.ID, "Timer"
    ' ---- its own procedures run where they are called
    CheckIs FShared.WhereAmI("early"), Me1, "a procedure of the form"
    CheckIs FShared.lblA.Caption, "early", "what it did"
    Set O = FShared
    CheckIs O.WhereAmI("late"), Me1, "the same, late bound"
    CheckIs O.lblA.Caption, "late", "what that did"
    ' ---- unloaded by another thread: the event there, the thread ends
    Stage "unload"
    Unload FShared
    CheckIs FShared.GoneBy, T.ID, "Form_Unload"
    Check T.Wait(3000), "the thread ends with its last form"
    CheckIs Forms.Count, 0, "forms"
    ' ---- who reads next has it
    Stage "next"
    FShared.Loads = 0
    FShared.txtA.Text = "mine"
    CheckIs FShared.Loads, 1, "loaded again"
    CheckIs FShared.LoadedBy, Me1, "by who used it"
    CheckIs FShared.ChangedBy, Me1, "its events"
    Unload FShared
    ' ---- many want to load it at once: one does
    Stage "race"
    For i = 1 To 60
        FShared.Loads = 0
        Racers = 0: Started = 0
        Set A = CallNew Racer()
        Set B = CallNew Racer()
        Do While AtomicAdd(Started, 0) < 2: Pause 1: Loop
        AtomicExchange Racers, 1
        ' (the winner lives with its form: who unloads it ends it)
        Do While AtomicAdd(Started, 0) < 4
            Pause 1: k = k + 1
            If k > 20000 Then Exit Do
        Loop
        CheckIs FShared.Loads, 1, "loads in round " & i
        Check FShared.LoadedBy = A.ID Or FShared.LoadedBy = B.ID, "one of the two"
        Unload FShared
        Check A.Wait(5000) And B.Wait(5000), "both end in round " & i
    Next i
    ' ---- two threads use each other's forms at the same time
    Stage "each other"
    Set A = CallNew Pinger(0)
    Set B = CallNew Pinger(1)
    Check A.Wait(30000), "the first": Check B.Wait(30000), "the second"
    CheckIs A.Result, "2000/0", "the first's form"
    CheckIs B.Result, "2000/0", "the second's form"
    CheckIs Forms.Count, 0, "forms at the end"
    TkDone
End Sub
Sub Racer()
    AtomicAdd Started, 1
    Do While AtomicAdd(Racers, 0) = 0: Loop
    FShared.lblA.Caption = "raced"
    AtomicAdd Started, 1
End Sub
Function Pinger(ByVal No As Long) As String
    Dim F As FPing, i As Long
    Set F = New FPing
    F.Move 4500 + No * 3000, 600
    F.Caption = "ping " & No
    F.Show
    Set Ping(No) = F
    AtomicAdd Ready1, 1
    Do While AtomicAdd(Ready1, 0) < 2: DoEvents: Loop
    For i = 1 To 2000
        Ping(1 - No).txtP.Text = CStr(i)
        If Ping(1 - No).txtP.Text <> CStr(i) Then Check False, "what " & No & " wrote"
    Next i
    AtomicAdd Ready1, 1
    Do While AtomicAdd(Ready1, 0) < 4: DoEvents: Loop
    Pinger = F.Hits & "/" & F.Wrong
    Unload F
End Function
