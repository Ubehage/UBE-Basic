Attribute VB_Name = "MThreads"
' Forms and controls used by several threads (compiler/DESIGN.md "Forms and threads"). See README.md.
Option Explicit

Public Gate As New Collection
Public LoadThread As Long, EventThread As Long, OwnThread As Long, UnloadThread As Long, TickThread As Long, Ticks As Long
Private mMain As Long, mPhase As Long, mGood As Long, mBad As Long, mDone As Long
Private mFont As StdFont
Private mMutex As New Mutex
Private mSpend As Double         ' how long who has a lock keeps it, in seconds
Public Holding As Boolean        ' FMain draws itself for the test "hold"

Public Sub Say(ByVal Text As String)
    SyncLock Gate
        ' (closed each time: what is there stays when the program breaks down)
        Open "FormThreads.txt" For Append As #1
        Print #1, Text
        Close #1
    End SyncLock
End Sub

Public Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    SyncLock Gate
        If CStr(Got) = CStr(Wanted) Then
            mGood = mGood + 1
        Else
            mBad = mBad + 1
            Say "WRONG " & What & ": " & Got & " and not " & Wanted
        End If
    End SyncLock
End Sub

' (with the events of this thread's forms)
Private Sub Lives(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds: DoEvents: Loop
End Sub

Private Sub Spend(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds: Loop
End Sub

' ---------------------------------------------------------------- 1: Main's form, used by another thread

Public Sub Uses()
    Dim o As Object, c As Control, f As Form, n As Long, b As Long, s As String, me_ As Long, v As Variant
    me_ = App.ThreadID
    FMain.Text1.Text = "worker"
    Check "text", FMain.Text1.Text, "worker"
    Check "Change's thread", EventThread, mMain
    b = 5
    Check "own function", FMain.Sum(1, b), 7
    Check "its ByRef", b, 6
    Check "its thread", OwnThread, me_
    Check "its label", FMain.Label1.Caption, "sum 7"
    On Error Resume Next
    FMain.Text1.MaxLength = -1
    Check "error", Err.Number, 380
    Check "its text", Err.Description <> "", True
    Err.Clear
    FMain.List1.ListIndex = 5
    Check "second error", Err.Number, 380
    Err.Clear
    Set o = FMain.Controls("Nobody")
    Check "error of Controls", Err.Number, 730
    Err.Clear
    On Error GoTo 0
    For Each c In FMain.Controls
        n = n + 1
        s = s & c.Name & " "
    Next
    Check "For Each over Controls", n, 6
    Check "Controls.Count", FMain.Controls.Count, 6
    n = 0
    For Each f In Forms: n = n + 1: Next
    Check "For Each over Forms", n, Forms.Count
    Set o = FMain
    o.Caption = "late"
    Check "late binding", o.Caption, "late"
    CallByName FMain.Text1, "Text", VbLet, "by name"
    Check "CallByName", CallByName(FMain.Text1, "Text", VbGet), "by name"
    Set c = FMain.Text1
    c.Move 100, 150, 2000, 300
    Check "Move", c.Left & " " & c.Top & " " & c.Width, "100 150 2000"
    For n = 1 To 200: FMain.List1.AddItem "item " & n: Next
    Check "ListCount", FMain.List1.ListCount, 200
    FMain.List1.ListIndex = 7
    Check "List1", FMain.List1.Text, "item 8"
    Load FMain.Command1(1)
    FMain.Command1(1).Top = 2000: FMain.Command1(1).Caption = "One": FMain.Command1(1).Visible = True
    Check "control array", FMain.Command1.Count & FMain.Command1(1).Caption, "2One"
    Unload FMain.Command1(1)
    Check "array after Unload", FMain.Command1.Count, 1
    FMain.mnuOne.Checked = True: FMain.mnuOne.Caption = "&Uno"
    Check "menu", FMain.mnuOne.Checked & FMain.mnuOne.Caption, "True&Uno"
    FMain.Font.Name = "Courier New": FMain.Font.Size = 12
    Check "font", FMain.FontName & " " & FMain.FontSize, "Courier New 12"
    Set mFont = New StdFont
    mFont.Name = "Arial"
    Set FMain.Text1.Font = mFont
    mFont.Bold = True
    Check "shared font", FMain.Text1.FontBold & FMain.Text1.Font.Name, "TrueArial"
    FMain.AutoRedraw = True
    FMain.Line (0, 3000)-(300, 3300), vbRed, BF
    Check "Line and Point", FMain.Point(150, 3150), vbRed
    FMain.CurrentX = 500: FMain.CurrentY = 3000: FMain.Print "printed"
    Check "Print", FMain.CurrentY > 3000, True
    FMain.Cls
    FMain.AutoRedraw = False
    v = FMain.ScaleX(1, vbInches, vbTwips)
    Check "ScaleX", CLng(v), 1440
    Check "Screen", Screen.Width > 0 And Screen.TwipsPerPixelX > 0 And Screen.FontCount > 0, True
    Screen.MousePointer = vbHourglass
    Check "MousePointer", Screen.MousePointer, vbHourglass
    Screen.MousePointer = vbDefault
    Check "DoEvents of another thread", DoEvents() >= 0, True
End Sub

' ---------------------------------------------------------------- 2: forms of its own

Public Sub Makes()
    Dim f As FOther, i As Long, n As Long
    For i = 1 To 10
        Set f = New FOther
        f.Caption = "thread " & App.ThreadID
        f.Show
        For n = 1 To 20
            f.Text1.Text = "text " & n
            If f.Text1.Text <> "text " & n Then Check "text of my own form", f.Text1.Text, "text " & n
        Next
        If f.Changes <> 20 Then Check "its events", f.Changes, 20
        Unload f
        Set f = Nothing
    Next
    AtomicAdd mDone, 1
End Sub

' ---------------------------------------------------------------- 3: a form lives on the thread that loads it, whatever the others do

Public Sub First()
    Ticks = 0
    FOther.Show
    Check "the form's thread is the one that loads it", LoadThread, App.ThreadID
    Lives 1
    Check "it lives while Main computes", Ticks > 10, True
    Check "its events are here", TickThread, App.ThreadID
    Check "Forms.Count", Forms.Count, 1
    Unload FOther
    Check "Forms.Count after Unload", Forms.Count, 0
    mPhase = 1
End Sub

' ---------------------------------------------------------------- 4: waiting

Public Sub InLock()
    SyncLock Gate
        FMain.Text1.Text = "in lock " & FMain.Changes
        FMain.Caption = "in lock"
    End SyncLock
End Sub

Public Sub HoldsLock()
    SyncLock Gate
        mPhase = 1
        Spend mSpend
        FMain.Caption = "holder " & FMain.Changes
    End SyncLock
End Sub

Public Sub HoldsMutex()
    mMutex.Enter
    mPhase = 1
    Spend 3 * mSpend
    FMain.Caption = "mutex"
    mMutex.Leave
End Sub

Public Sub Modal()
    Dim f As New FOther
    f.CloseAt = 5
    f.Show vbModal
    Check "after the modal form", Forms.Count, 1
End Sub

Public Sub WhileModal()
    Dim i As Long
    Do Until Forms.Count = 2: Loop
    For i = 1 To 50: FMain.Label1.Caption = "modal " & i: Next
    Check "label under a modal form", FMain.Label1.Caption, "modal 50"
    FOther.CloseAt = 1
End Sub

Public Sub Slow()
    Spend 0.4
    FMain.Hide
    FMain.Show
    Spend 0.4
End Sub

Public Sub Hammer()
    Dim i As Long
    For i = 1 To 500
        SyncLock Gate
            FMain.Text1.Text = CStr(i) & " " & App.ThreadID
        End SyncLock
        FMain.Tag = FMain.Tag & "x"
    Next
End Sub

' ---------------------------------------------------------------- 5: after Main

Public Sub Last()
    Spend 0.5
    FOther.CloseAt = 10
    FOther.Show
    Do While Forms.Count > 0: DoEvents: Loop
    Check "a form after Main has ended", LoadThread = App.ThreadID And TickThread = LoadThread, True
    Say "good " & mGood & ", wrong " & mBad
End Sub

' ---------------------------------------------------------------- 6: FormThreads repeat: what could wait in a circle, 200 times

Private Sub Rounds()
    Dim t As Thread, u As Thread, i As Long
    mSpend = 0.005
    FMain.Show
    For i = 1 To 200
        ' Main waits for a thread whose statement needs the form and has the lock that the form's event wants
        Set t = CallNew InLock: t.Wait
        ' Main waits for the lock of a thread that needs the form
        mPhase = 0
        Set t = CallNew HoldsLock
        Do Until mPhase = 1: Loop
        SyncLock Gate
            If Left$(FMain.Caption, 6) <> "holder" Then Check "round " & i & ", lock", FMain.Caption, "holder"
        End SyncLock
        t.Wait
        ' the same with a Mutex, and two threads that want the form and the lock at the same time
        mPhase = 0
        Set t = CallNew HoldsMutex
        Do Until mPhase = 1: Loop
        Set u = CallNew InLock
        mMutex.Enter
        mMutex.Leave
        u.Wait
        t.Wait
        ' a thread's modal form while Main waits, and Main's while a thread uses the form under it
        Set t = CallNew Modal: t.Wait
        Set t = CallNew WhileModal
        FOther.CloseAt = 0
        FOther.Show vbModal
        t.Wait
        If i Mod 50 = 0 Then Say "round " & i
    Next
    Unload FMain
    Unload FOther
End Sub

' ---------------------------------------------------------------- 7: FormThreads hold: Main waits 6 seconds, and another program's window goes over the form

Private Sub Hold()
    Dim t As Thread, k As Long
    Holding = True
    FMain.Move 1500, 1500, 6000, 4500
    FMain.Show
    DoEvents
    k = FMain.Paints
    Set t = CallNew Sleeps
    Shell App.Path & IIf(InStr(App.Path, "/") > 0, "/Cover", "\Cover.exe"), vbNormalNoFocus
    t.Wait
    Say "drawn " & (FMain.Paints - k) & " times during the wait"
    Unload FMain
End Sub

Public Sub Sleeps()
    Spend 3
    FMain.Caption = "3 seconds"
    ' the form is covered, uncovered and made larger by this thread too
    FMain.WindowState = vbMinimized
    FMain.WindowState = vbNormal
    FMain.Width = 7000
    Spend 3
End Sub

Sub Main()
    Dim t As Thread, u(1 To 6) As Thread, i As Long, n As Long, k As Long, x As Double
    Open "FormThreads.txt" For Output As #1
    Close #1
    mMain = App.ThreadID
    If Trim$(Command$) = "repeat" Then Rounds: Say "rounds done, wrong " & mBad: Exit Sub
    If Trim$(Command$) = "hold" Then Hold: Exit Sub
    mSpend = 0.1
    ' Main computes: the form is another thread's
    Set t = CallNew First
    Do Until mPhase = 1: Loop
    t.Wait
    Say "3 first form by a worker"
    ' Main loads the next first form
    FMain.Show
    Check "Load's thread", LoadThread, mMain
    Set t = CallNew Uses: t.Wait
    Set t = CallNew Uses2
    Do While t.Running: DoEvents: Loop
    t.Wait
    Say "1 uses"
    FMain.Show
    Check "Main's again", LoadThread, mMain
    For i = 1 To 6: Set u(i) = CallNew Makes: Next
    For i = 1 To 6: u(i).Wait: Next
    Check "all six", mDone, 6
    Say "2 forms of threads"
    Check "Forms.Count", Forms.Count, 1
    For i = 1 To 50
        Set t = CallNew InLock: t.Wait
        mPhase = 0
        Set t = CallNew HoldsLock
        If i > 3 Then
            t.Wait
        Else
            Do Until mPhase = 1: Loop
            SyncLock Gate
                Check "caption by who had the lock", Left$(FMain.Caption, 6), "holder"
            End SyncLock
            t.Wait
        End If
    Next
    mPhase = 0
    Set t = CallNew HoldsMutex
    Do Until mPhase = 1: Loop
    Check "TryEnter in time", mMutex.TryEnter(50), False
    mMutex.Enter
    Check "caption by who had the mutex", FMain.Caption, "mutex"
    mMutex.Leave
    t.Wait
    Say "4 locks"
    For i = 1 To 10: Set t = CallNew Modal: t.Wait: Next
    Set t = CallNew WhileModal
    FOther.CloseAt = 0
    FOther.Show vbModal
    t.Wait
    Say "4 modal forms"
    ' a wait draws, but no timer comes
    FOther.CloseAt = 0
    FOther.Show
    DoEvents
    Ticks = 0: k = FMain.Paints
    x = Timer
    Set t = CallNew Slow
    Check "Wait in time", t.Wait(200), False
    Check "that long", Timer - x > 0.1 And Timer - x < 0.6, True              ' (the clock of a virtual machine is not exact; Slow takes 0.8 seconds)
    t.Wait
    Check "no timer in a wait", Ticks, 0
    Check "it was drawn", FMain.Paints > k, True
    x = Timer
    Do While Timer - x < 0.3: DoEvents: Loop
    Check "timers after it", Ticks > 0, True
    Unload FOther
    Say "4 waits"
    FMain.Tag = ""
    n = FMain.Changes
    For i = 1 To 6: Set u(i) = CallNew Hammer: Next
    For i = 1 To 6: u(i).Wait: Next
    Check "events of six threads", FMain.Changes - n, 3000
    Say "4 hammer"
    Unload FMain
    Check "Unload's thread", UnloadThread, mMain
    ' forms of workers while Main is in DoEvents
    For i = 1 To 20
        Set t = CallNew OneForm
        Do While t.Running: DoEvents: Loop
        t.Wait
    Next
    Say "3 while Main is in DoEvents"
    ' Main waits
    Set t = CallNew First: t.Wait
    Say "3 while Main waits"
    ' Main computes
    mPhase = 0
    Set t = CallNew First
    Do Until mPhase = 1: Loop
    t.Wait
    Say "3 again"
    FMain.Show
    Check "Load's thread again", LoadThread, mMain
    Unload FMain
    CallNew Last
End Sub

Public Sub OneForm()
    FOther.Show
    Check "a worker's form is its own", LoadThread, App.ThreadID
    FOther.Text1.Text = "x"
    Unload FOther
End Sub

Public Sub Uses2()
    FMain.Text1.Text = "again"
    FMain.List1.Clear
    Unload FMain
    Check "Unload by a worker", UnloadThread, mMain
    ' the form that it loads now is its own
    FMain.Show
    Check "the next one's thread", LoadThread, App.ThreadID
    FMain.Text1.Text = "mine"
    Check "and its event", EventThread, App.ThreadID
    Unload FMain
End Sub
