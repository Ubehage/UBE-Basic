Attribute VB_Name = "Owners"
' Each GtkForm belongs to the thread that loads it, and GTK has a thread of its own (compiler/DESIGN.md "GTK has a thread of its own"). Owners.exe writes
' owners.txt, which must end with "wrong 0" (1 minute). It starts itself for the ways to end. "cost": what calls of members take (ownerscost.txt).
' "show": three forms of three threads, one of them busy, for a picture.
Option Explicit
#If Win32 Then
Private Declare Function OpenProcess Lib "kernel32" (ByVal a As Long, ByVal i As Long, ByVal p As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal h As LongPtr, ByVal ms As Long) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal h As LongPtr) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal h As LongPtr) As Long
#End If
Private mGood As Long, mBad As Long, mStep As Long, mStop As Long, mAt As String, mPart As String
Private mForms(0 To 3) As GOwn, mWindows(0 To 1) As LongPtr
Private mGate As New Mutex

Public Sub Say(ByVal Text As String)
    Dim n As Integer
    mGate.Enter
    n = FreeFile
    Open "owners.txt" For Append As #n
    Print #n, Text
    Close #n
    mGate.Leave
End Sub

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    If CStr(Got) = CStr(Wanted) Then
        AtomicAdd mGood, 1
    Else
        AtomicAdd mBad, 1
        Say "WRONG " & What & ": " & Got & " and not " & Wanted
    End If
End Sub

Private Sub Spend(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds: Loop
End Sub

Private Sub Turn(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer - t < Seconds: DoEvents: Loop
End Sub

' Waits without events until the other side has come so far.
Private Function Reached(ByVal Number As Long) As Boolean
    Dim t As Double
    t = Timer
    Do While AtomicAdd(mStep, 0) < Number
        If Timer - t > 10 Then Say "WRONG step " & Number & " is not reached (" & mStep & ")": AtomicAdd mBad, 1: Exit Function
    Loop
    Reached = True
End Function

Private Sub Watches()
    Dim was As String, s As String, since As Double
    since = Timer
    Do While AtomicAdd(mStop, 0) = 0
        Spend 0.2
        s = mAt & mGood & mBad & mStep
        If s <> was Then was = s: since = Timer
        If Timer - since > 15 Then Say "WRONG it hangs in " & mAt: Say "wrong 1": End
    Loop
End Sub

Private Sub Part(ByVal Name As String)
    mPart = Name: mAt = Name: mStep = 0
    Say "- " & Name
End Sub

Private Sub At(ByVal Place As String)
    mAt = mPart & ", " & Place
End Sub

' ---- 1. A form of a worker while Main computes

Private Sub Worker1()
    Dim f As GOwn
    Set f = New GOwn
    f.Move 300, 600
    f.Caption = "Worker 1"
    f.Show
    Check "Load is the worker's", f.Home, App.ThreadID
    Turn 0.3
    f.Timer1.Enabled = True
    AppActivate "Worker 1"
    Turn 0.3
    SendKeys "ab", True: Turn 0.2
    Check "keys come while Main computes", f.Text1.Text, "ab"
    SendKeys "%p", True: Turn 0.2
    Check "Click while Main computes", f.Clicks, 1
    Turn 0.5
    Check "its timer runs while Main computes", f.Ticks > 8, True
    Unload f
    Check "events on another thread", f.Strange, 0
    Check "its events", Trim$(f.Log), "Load Activate Validate QueryUnload Unload"
    AtomicAdd mStep, 1
End Sub

' ---- 2. One form by its name

Private Sub Names(ByVal P As LongPtr)
    Check "the form by its name is the same", ObjPtr(GOwn), P
    GOwn.Text1.Text = "worker"
    Check "its text", GOwn.Text1.Text, "worker"
    Check "its thread is not this one", GOwn.Home <> App.ThreadID, True
    AtomicAdd mStep, 1
End Sub

' ---- 3. Busy beside free

Private Sub Worker3(ByVal Number As Long)
    Dim f As GOwn
    Set f = New GOwn
    f.Caption = "Lane " & Number
    f.Move 300 + Number * 4700, 600
    f.Show
    Set mForms(Number) = f: mWindows(Number) = f.hWnd
    Turn 0.3
    AtomicAdd mStep, 1
    If Number = 0 Then
        If Not Reached(3) Then Exit Sub
        Check "what came while it was busy waits", f.Text1.Text, ""
        Check "its clicks wait too", f.Clicks, 0
        Turn 0.5
        Check "and comes in its order after it", f.Text1.Text, "xyz"
        Check "the click after it", f.Clicks, 1
    Else
        Do While AtomicAdd(mStep, 0) < 4: DoEvents: Loop
    End If
    AtomicAdd mStep, 1
    Do While AtomicAdd(mStep, 0) < 6: DoEvents: Loop
    Unload f
    Check "events on another thread", f.Strange, 0
    Set mForms(Number) = Nothing
End Sub

' (On Windows AppActivate asks each window of this program for its title, and that of a busy thread does not answer.)
Private Sub Front(ByVal Number As Long)
#If Win32 Then
    Check "lane " & Number & " comes to the front", SetForegroundWindow(mWindows(Number)) <> 0, True
#Else
    AppActivate "Lane " & Number
#End If
End Sub

Private Sub Busy()
    Dim t(0 To 1) As Thread, i As Long, a As LongLong
    For i = 0 To 1: Set t(i) = CallNew Worker3(i): Next
    If Not Reached(2) Then Exit Sub
    ' (the first one computes now)
    At "Lane 0": Front 0: Spend 0.3
    At "xyz": SendKeys "xyz": Spend 0.2
    At "%p": SendKeys "%p": Spend 0.3
    At "Lane 1": Front 1: Spend 0.3
    At "free": SendKeys "free": Spend 0.4
    At "a call": Check "a form beside a busy one takes keys", mForms(1).Text1.Text, "free"
    At "frames": a = Frames()
    At "labels"
    For i = 1 To 20: mForms(1).Label1.Caption = "step " & i: Spend 0.03: Next
    AtomicAdd mStep, 1
    Spend 0.8
    AtomicAdd mStep, 1
    For i = 0 To 1: t(i).Wait: Next
End Sub

' ---- 4. Calls while GTK's event has no answer yet

Private Sub Answers()
    Dim f As GOwn, i As Long
    Set f = New GOwn
    f.Caption = "Answers": f.Move 300, 600: f.Show
    Set f.Other = mForms(3)
    f.Mode = "deep"
    AppActivate "Answers": Turn 0.3
    For i = 1 To 20: SendKeys "a": Turn 0.02: Next
    Turn 0.3
    Check "keys with calls inside", f.Text1.Text, String$(20, "a")
    Check "what KeyDown and KeyPress wrote", Len(f.Text2.Text), 40
    Check "what KeyDown wrote on another thread's form", Len(mForms(3).Text2.Text), 20
    SendKeys "{TAB}", True: Turn 0.2
    Check "Validate with a call inside", f.Label1.Caption, "valid"
    f.Mode = "stay"
    SendKeys "%{F4}": Turn 0.5
    Check "QueryUnload says no", f.Label1.Caption & f.Visible, "staysTrue"
    Unload f
    Set f.Other = Nothing
    Check "events on another thread", f.Strange, 0
End Sub

Private Sub Lends()
    Dim f As GOwn
    Set f = New GOwn
    f.Caption = "Lends": f.Move 5500, 600: f.Show
    Set mForms(3) = f
    AtomicAdd mStep, 1
    Do While AtomicAdd(mStep, 0) < 2: DoEvents: Loop
    Unload f
    Set mForms(3) = Nothing
End Sub

' ---- 5. Two threads that use each other's forms in events of their own

Private Sub Crosses(ByVal Number As Long)
    Dim f As GOwn
    Set f = New GOwn
    f.Move 300 + Number * 4700, 5000: f.Show
    Set mForms(Number) = f
    AtomicAdd mStep, 1
    Do While AtomicAdd(mStep, 0) < 2: DoEvents: Loop
    Set f.Other = mForms(1 - Number)
    f.Mode = "cross": f.Timer1.Interval = 1: f.Timer1.Enabled = True
    Turn 2
    f.Timer1.Enabled = False
    AtomicAdd mStep, 1
    Do While AtomicAdd(mStep, 0) < 4: DoEvents: Loop
    Check "rounds of two that use each other", f.Rounds > 20, True
    Set f.Other = Nothing
    Turn 0.2
    AtomicAdd mStep, 1
    Do While AtomicAdd(mStep, 0) < 6: DoEvents: Loop
    Unload f
    Set mForms(Number) = Nothing
End Sub

' ---- 6. Modal forms

Private Sub ModalWorker(ByVal OverMain As Boolean)
    Dim f As GOwn
    Set f = New GOwn
    f.Caption = "Modal": f.Move 5500, 600
    f.CloseAt = 25: f.Timer1.Enabled = True
    If OverMain Then f.Show vbModal, mForms(2) Else f.Show vbModal
    Check "the modal form is gone", InStr(f.Log, "Unload ") > 0, True          ' (Visible would load it again, and the thread would stay for it)
    AtomicAdd mStep, 1
End Sub

Private Sub Modals()
    Dim f As GOwn, t As Thread
    Set f = New GOwn
    f.Caption = "Main's": f.Move 300, 600: f.Show
    Set mForms(2) = f
    Turn 0.3
    At "the first"
    Set t = CallNew ModalWorker(False)
    Turn 0.3
    AppActivate "Main's": Turn 0.2
    SendKeys "m", True: Turn 0.2
    Check "a modal form of a worker does not hold Main's", f.Text1.Text, "m"
    At "the first goes": Do While AtomicAdd(mStep, 0) < 1: DoEvents: Loop
    At "its thread": t.Wait
    At "the second": Set t = CallNew ModalWorker(True)
    Turn 0.3
    SendKeys "n", True: Turn 0.2
    Check "as its owner it is held", f.Text1.Text, "m"
    At "the second goes": Do While AtomicAdd(mStep, 0) < 2: DoEvents: Loop
    At "its thread too": t.Wait
    At "after": AppActivate "Main's": Turn 0.3
    SendKeys "o", True: Turn 0.3
    Check "and free after it", InStr(f.Text1.Text, "o") > 0, True
    Set mForms(2) = Nothing
    Unload f
End Sub

' ---- 7. The ways to end, each in a program of its own. The text must be there, and nothing about GTK's thread

Private Sub Hammers()
    Dim f As GOwn
    Set f = New GOwn
    f.Show
    Do: f.Text1.Text = "h" & Len(f.Text1.Text): f.Label1.Caption = f.Text1.Text: AtomicAdd mStep, 1: Loop
End Sub

Private Sub EndsIt()
    Spend 0.5
    Said "ended by a worker"
    End
End Sub

Private Sub Said(ByVal Text As String)
    Dim n As Integer
    n = FreeFile
    Open "ownersend.txt" For Output As #n
    Print #n, Text
    Close #n
End Sub

Private Sub Ends(ByVal How As String)
    Dim t As Thread, f As GOwn
    Select Case How
    Case "end1": Set t = CallNew Hammers: Do While AtomicAdd(mStep, 0) < 50: Loop: Said "ended by Main": End
    Case "end2": Set t = CallNew EndsIt: Hammers
    Case "end3": GOwn.Show: Turn 0.3: Said "Main has ended": Unload GOwn
    Case "end4": Set t = CallNew EndsIt: GOwn.Show vbModal
    Case "end5": GOwn.Show: Turn 0.3: Said "an error": Err.Raise 5
    End Select
End Sub

Private Sub EndWays()
    Dim i As Long, me_ As String, s As String, t As Double, n As Integer
    me_ = App.Path & IIf(InStr(App.Path, "\") > 0, "\", "/") & App.EXEName
    For i = 1 To 4
        If Dir$("ownersend.txt") <> "" Then Kill "ownersend.txt"
        t = Timer
        ShellWait """" & me_ & """ end" & i
        s = ""
        If Dir$("ownersend.txt") <> "" Then n = FreeFile: Open "ownersend.txt" For Input As #n: Line Input #n, s: Close #n
        Check "way to end " & i, s, Choose(i, "ended by Main", "ended by a worker", "Main has ended", "ended by a worker")
        Check "way to end " & i & " in time", IIf(Timer - t < 3, "yes", Format$(Timer - t, "0.0") & " s"), "yes"
    Next
End Sub

Private Sub ShellWait(ByVal Command As String)
    Dim p As Long, t As Double
    p = Shell(Command, vbNormalFocus)
#If Win32 Then
    Dim h As LongPtr
    h = OpenProcess(&H100000, 0, p)
    If WaitForSingleObject(h, 15000) <> 0 Then Say "WRONG " & Command & " does not end": AtomicAdd mBad, 1
    CloseHandle h
#Else
    Dim s As String, n As Integer
    t = Timer
    Do
        Spend 0.02
        s = ") Z"
        On Error Resume Next
        n = FreeFile: Open "/proc/" & p & "/stat" For Input As #n: Line Input #n, s: Close #n
        On Error GoTo 0
        If InStr(s, ") Z") > 0 Then Exit Sub
    Loop While Timer - t < 15
    Say "WRONG " & Command & " does not end": AtomicAdd mBad, 1
#End If
End Sub

' ---- what a call costs

Private Sub Costs(ByVal F As GOwn, ByVal Who As String)
    Dim i As Long, k As Long, s As String, n As Long, t As Double, x As Single, d As Double
    Const N_ As Long = 3000
    For k = 1 To 8
        t = Timer
        For i = 1 To N_
            Select Case k
            Case 1: s = F.Label1.Caption
            Case 2: s = F.Text1.Text
            Case 3: F.Label1.Caption = "c" & i
            Case 4: F.Text1.Text = "t" & i
            Case 5: x = F.Text1.Left
            Case 6: F.Command1.Enabled = (i And 1) = 0
            Case 7: F.Text1.SelStart = i And 1
            Case 8: n = F.Text1.SelStart
            End Select
        Next
        d = Timer - t
        Open "ownerscost.txt" For Append As #2
        Print #2, Who & Choose(k, "read Label.Caption", "read TextBox.Text", "write Label.Caption", "write TextBox.Text", "read Left", "write Enabled", "write SelStart", "read SelStart") & _
            ": " & Replace(Format$(d / N_ * 1000000, "0.00"), ",", ".") & " us"
        Close #2
    Next
End Sub

Private Sub CostWorker()
    Costs GOwn, "another thread, "
    AtomicAdd mStep, 1
End Sub

Private Sub Cost()
    Dim t As Thread
    Open "ownerscost.txt" For Output As #2: Close #2
    GOwn.Show: Turn 0.5
    Costs GOwn, "its own thread, "
    Turn 0.5
    Set t = CallNew CostWorker
    Do While AtomicAdd(mStep, 0) < 1: DoEvents: Loop
    t.Wait
    Unload GOwn
End Sub

' ---- the picture

Private Sub Shown(ByVal Number As Long)
    Dim f As GOwn, t As Double
    Set f = New GOwn
    f.Caption = "Thread " & Number: f.Move 300 + (Number - 1) * 4700, 900
    f.Text1.Text = IIf(Number = 2, "its thread computes", "its thread waits for events")
    f.Show
    t = Timer
    Do While Timer - t < 10
        f.Label1.Caption = "seconds " & Int(Timer - t) & ", thread " & Number
        If Number <> 2 Then DoEvents
    Loop
    Unload f
End Sub

Sub Main()
    Dim t As Thread, w As Thread, i As Long, u(1 To 3) As Thread, n As Integer
    Select Case Command$
    Case "": 
    Case "cost": Cost: Exit Sub
    Case "show"
        For i = 1 To 3: Set u(i) = CallNew Shown(i): Next
        For i = 1 To 3: u(i).Wait: Next
        Exit Sub
    Case Else: Ends Command$: Exit Sub
    End Select
    Open "owners.txt" For Output As #1
    Close #1
    Set w = CallNew Watches
    Part "a worker's form while Main computes"
    Set t = CallNew Worker1
    i = Reached(1): t.Wait
    Part "one form by its name"
    GOwn.Show
    Set t = CallNew Names(ObjPtr(GOwn))
    Do While AtomicAdd(mStep, 0) < 1: DoEvents: Loop
    t.Wait
    Unload GOwn
    Part "a busy thread beside a free one"
    Busy
    Part "calls inside an event"
    Set t = CallNew Lends
    If Reached(1) Then Answers
    AtomicAdd mStep, 1
    t.Wait
    Part "two that use each other"
    For i = 0 To 1: Set u(i + 1) = CallNew Crosses(i): Next
    For i = 1 To 2: u(i).Wait: Next
    Part "modal forms"
    Modals
    Part "ways to end"
    EndWays
    Check "Forms.Count", Forms.Count, 0
    AtomicAdd mStop, 1
    w.Wait
    Say "good " & mGood & ", wrong " & mBad
End Sub
