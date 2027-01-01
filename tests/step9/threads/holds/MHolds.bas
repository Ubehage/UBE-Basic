Attribute VB_Name = "MHolds"
' Locks, and threads that use each other's forms: who may be in a SyncLock block, and that nobody waits for ever.   Holds CASE [ROUNDS]
Option Explicit
Public gGate(1 To 4) As Mutex, gForm(1 To 4) As FHold
Public gStay As Long, gEvents As Long, gWay As String, gAnswer As Long, gInLock As Boolean, gPaintLocks As Boolean
Private mInside(1 To 4) As Long, mCount(1 To 4) As Long, mReady As Long, mGo As Long, mOver As Long, mRounds As Long
#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XResizeWindow Lib "libX11.so.6" (ByVal D As LongPtr, ByVal W As LongPtr, ByVal Wide As Long, ByVal High As Long) As Long
Private Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal D As LongPtr) As Long
#Else
Private Declare Function FindWindowW Lib "user32" (ByVal Class As LongPtr, ByVal Title As LongPtr) As LongPtr
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As LongPtr, ByVal R As LongPtr, ByVal Erase1 As Long) As Long
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
#End If

' The body of everything that wants lock K: it must be alone.
Public Sub InLock(ByVal K As Long, ByVal Milliseconds As Long)
    Dim n As Long, was As Long
    SyncLock gGate(K)
        n = AtomicAdd(mInside(K), 1)
        Check n = 1, "inside lock " & K & " at once: " & n
        was = mCount(K)
        Nap Milliseconds
        mCount(K) = was + 1
        AtomicAdd mInside(K), -1
    End SyncLock
End Sub

' The same with a use of somebody's form in the middle; an event of that which wants the lock is no stranger.
Private Sub InLockWith(ByVal K As Long, ByVal F As FHold, ByVal Text As String)
    Dim was As Long
    SyncLock gGate(K)
        was = mCount(K)
        F.txtPlain.Text = Text
        CheckIs mCount(K), was, "what lock " & K & " protects, after the use of a form in it"
        mCount(K) = was + 1
    End SyncLock
End Sub

Sub Main()
    Dim w() As String, i As Long
    w = Split(Command$ & " 1", " ")
    mRounds = Val(w(1))
    gWay = w(0)
    For i = 1 To 4: Set gGate(i) = New Mutex: Next
    WatchBegins gWay, 60
    Select Case gWay
    Case "twoin": TwoIn
    Case "middle": Crowd 2, 1
    Case "circle": Crowd 2, 2
    Case "circle3": Crowd 3, 2
    Case "circles": Crowd 4, 3
    Case "between": Between
    Case "waiter": Waiter
    Case "waitcircle", "dialogcircle": FarCircle
    Case "activate", "enter", "focus", "timer": Dialog
    Case "print": PrintDialog
    Case "printend": PrintEnd
    Case "progress": Progress
    Case "events": EventsInLock
    Case "box": BoxInLock
    Case "paint": PaintInLock
    Case "order": Order
    Case "mutex": TakeAndGive
    Case "busy": Busy
    Case "gone": AllGone
    Case Else: Note "no such case": WatchOver
    End Select
End Sub

' ---- threads with a form each

' The thread has form K, and shows it until the end.
Private Sub HasForm(ByVal K As Long, ByVal Serves As Boolean)
    Set gForm(K) = New FHold
    gForm(K).Left = 300 + 4000 * ((K - 1) Mod 2): gForm(K).Top = 600 + 2400 * ((K - 1) \ 2)
    gForm(K).Caption = "form " & K
    gForm(K).Show
    AtomicAdd mReady, 1
    If Not Serves Then Exit Sub
    Do Until AtomicAdd(mOver, 0) <> 0: DoEvents: Nap 1: Loop
    Unload gForm(K)
End Sub

Private Sub WaitFor(Number As Long, ByVal Value As Long)
    Do Until AtomicAdd(Number, 0) >= Value: Nap 1: Loop
End Sub

' All threads that come here go on at the same moment.
Private Sub Together(ByVal Round As Long, ByVal Threads As Long)
    AtomicAdd mGo, 1
    Do Until AtomicAdd(mGo, 0) >= Round * Threads: DoEvents: Loop
End Sub

' ---- the cases

' Eight threads with a form each end at the same moment: on Linux each closes its connection to the X server then.
Private Sub AllGone()
    Dim t(1 To 8) As Thread, i As Long, k As Long
    For i = 1 To mRounds
        mReady = 0: mGo = 0
        For k = 1 To 8: Set t(k) = CallNew Goes(): Next
        For k = 1 To 8: t(k).Wait: Next
    Next
    CheckIs gEvents, 8 * mRounds, "threads that had a form"
    WatchOver
End Sub

Sub Goes()
    Dim f As New FHold
    f.txtPlain.Text = "here"
    AtomicAdd mReady, 1
    Do Until AtomicAdd(mReady, 0) >= 8: Nap 1: Loop
    Unload f
    Set f = Nothing
    AtomicAdd mGo, 1
    Do Until AtomicAdd(mGo, 0) >= 8: Loop
End Sub

' The holder uses a form of Main, whose event gets the lock; meanwhile a third thread uses the holder's form.
Private Sub TwoIn()
    Dim t As Thread
    gStay = 20
    Set t = CallNew Holder()
    HasForm 1, True
    t.Wait
    CheckIs mCount(1), 2 * mRounds, "events that had the lock"
    WatchOver
End Sub

Sub Holder()
    Dim i As Long, t As Thread
    HasForm 2, False
    WaitFor mReady, 2
    Set t = CallNew Stranger()
    For i = 1 To mRounds
        SyncLock gGate(1)
            gForm(1).txtLock.Text = "holder " & i
        End SyncLock
        DoEvents
    Next
    Do While t.Running: DoEvents: Loop
    Unload gForm(2)
    AtomicExchange mOver, 1
End Sub

Sub Stranger()
    Dim i As Long
    For i = 1 To mRounds: Nap 10: gForm(2).txtLock.Text = "stranger " & i: Next
End Sub

' N threads, each with a form and a lock (Kind 1: the same lock for all), use in that lock the form of the next one; kind 3: two circles of two that close at once.
Private Sub Crowd(ByVal N As Long, ByVal Kind As Long)
    Dim t(1 To 4) As Thread, i As Long, all As Long
    For i = 1 To N: Set t(i) = CallNew InCrowd(i, N, Kind): Next
    For i = 1 To N: t(i).Wait: Next
    For i = 1 To 4: all = all + mCount(i): Next
    CheckIs all, N * mRounds, "rounds in the locks"
    CheckIs gEvents, N * mRounds, "events"
    WatchOver
End Sub

Sub InCrowd(ByVal K As Long, ByVal N As Long, ByVal Kind As Long)
    Dim i As Long, other As Long
    HasForm K, False
    WaitFor mReady, N
    other = K Mod N + 1
    If Kind = 3 Then other = ((K - 1) Xor 1) + 1
    For i = 1 To mRounds
        Together i, N
        InLockWith IIf(Kind = 1, 1, K), gForm(other), K & "-" & i
    Next
    Together mRounds + 1, N
    Unload gForm(K)
End Sub

' The thread in the middle has no lock, but works for one that has: a stranger's event on it may not get in its way.
Private Sub Between()
    Dim a As Thread, b As Thread, i As Long
    Set a = CallNew HasForm(1, True)
    Set b = CallNew HasForm(2, True)
    WaitFor mReady, 2
    Set gForm(1).Other = gForm(2)
    gStay = 3
    Set a = CallNew Strangers(1)
    For i = 1 To mRounds
        SyncLock gGate(1)
            gForm(1).txtCalls.Text = "round " & i
            mCount(1) = mCount(1) + 1
        End SyncLock
    Next
    a.Wait
    CheckIs mCount(1), 2 * mRounds, "rounds and events"
    CheckIs gEvents, 2 * mRounds, "events of the two forms"
    Set gForm(1).Other = Nothing
    AtomicExchange mOver, 1
    WatchOver
End Sub

Sub Strangers(ByVal K As Long)
    Dim i As Long
    For i = 1 To mRounds: gForm(K).txtLock.Text = "stranger " & i: Next
End Sub

' A lock around Wait: what the other thread does with the form is what this one waits for.
Private Sub Waiter()
    Dim i As Long, t As Thread, s As Thread
    HasForm 1, False
    For i = 1 To mRounds
        SyncLock gGate(1)
            Set t = CallNew Uses(1, "round " & i)
            t.Wait
        End SyncLock
    Next
    CheckIs mCount(1), mRounds, "events"
    Unload gForm(1)
    WatchOver
End Sub

Sub Uses(ByVal K As Long, ByVal Text As String)
    gForm(K).txtLock.Text = Text
End Sub

' Circles over t.Wait and over a dialog: this thread waits with lock 1 for a thread or a dialog, that one for form 3, whose thread waits with lock 3 for form 1.
Private Sub FarCircle()
    Dim i As Long, t As Thread, h As Thread, d As Thread
    HasForm 1, False
    Set t = CallNew HasThird()
    If gWay = "dialogcircle" Then gWay = "far": Set d = CallNew HasDialog()
    WaitFor mReady, IIf(d Is Nothing, 2, 3)
    For i = 1 To mRounds
        AtomicExchange mGo, 0
        SyncLock gGate(1)
            AtomicExchange mGo, 1
            Nap i Mod 5
            If d Is Nothing Then
                Set h = CallNew UsesThird()
                h.Wait
            Else
                FAsk.tmrAsk.Interval = 1 + i Mod 7
                FAsk.tmrAsk.Enabled = True
                FAsk.Show vbModal
            End If
            mCount(1) = mCount(1) + 1
        End SyncLock
        Do Until AtomicAdd(mGo, 0) = 2: DoEvents: Loop
    Next
    AtomicExchange mOver, 1
    Do While t.Running: DoEvents: Loop
    CheckIs mCount(1), mRounds, "rounds"
    CheckIs mCount(3), mRounds, "rounds of the third"
    CheckIs gEvents, 2 * mRounds, "events"
    Unload gForm(1)
    WatchOver
End Sub

Sub UsesThird()
    SyncLock gGate(2)
        gForm(3).txtPlain.Text = "x" & gForm(3).txtPlain.Text
    End SyncLock
End Sub

Sub HasThird()
    HasForm 3, False
    Do Until AtomicAdd(mOver, 0) <> 0
        If AtomicCompareExchange(mGo, 3, 1) = 1 Then
            SyncLock gGate(3)
                gForm(1).txtPlain.Text = "y" & mCount(3)
                mCount(3) = mCount(3) + 1
            End SyncLock
            AtomicExchange mGo, 2
        End If
        DoEvents
    Loop
    Unload gForm(3)
End Sub

Sub HasDialog()
    Load FAsk
    AtomicAdd mReady, 1
    Do Until AtomicAdd(mOver, 0) <> 0: DoEvents: Nap 1: Loop
    Unload FAsk
End Sub

' Another thread shows Main's dialog modally: it goes on when the event that closes the dialog is over, and the lock that it has is lent to that event.
Private Sub Dialog()
    Dim t As Thread
    HasForm 1, False
    Load FAsk
    Set t = CallNew Asks()
    Do While t.Running: DoEvents: Nap 1: Loop
    Unload FAsk: Unload gForm(1)
    WatchOver
End Sub

Sub Asks()
    Dim i As Long, t As Thread
    For i = 1 To mRounds
        gInLock = (i Mod 2 = 0)
        AtomicExchange gAnswer, 0
        If gWay <> "activate" And gWay <> "enter" Then FAsk.tmrAsk.Enabled = True
        If gWay = "enter" Then Set t = CallNew Presses()
        If gInLock Then
            SyncLock gGate(1)
                FAsk.Show vbModal
                CheckIs AtomicAdd(gAnswer, 0), 5, "the answer, in a lock"
            End SyncLock
        Else
            FAsk.Show vbModal
            CheckIs AtomicAdd(gAnswer, 0), 5, "the answer"
        End If
        If Not t Is Nothing Then t.Wait
    Next
End Sub

Sub Presses()
    Do Until FAsk.Visible: Nap 20: Loop
    Nap 300
    #If Linux Then
        SendKeys "{ENTER}"
    #Else
        ' (the key comes to the button as from the keyboard, also when another program is in front)
        PostMessageW FAsk.cmdOK.hWnd, 256, 13, &H1C0001
        PostMessageW FAsk.cmdOK.hWnd, 257, 13, &HC01C0001^
    #End If
End Sub

' The dialog's event prints in the document of the thread that waits for the dialog.
Private Sub PrintDialog()
    Dim t As Thread
    HasForm 1, False
    Load FAsk
    Set t = CallNew PrintsAndAsks()
    Do While t.Running: DoEvents: Nap 1: Loop
    Unload FAsk: Unload gForm(1)
    Check True, ""
    WatchOver
End Sub

Sub PrintsAndAsks()
    Printer.Print "before the dialog"
    FAsk.tmrAsk.Enabled = True
    FAsk.Show vbModal
    Printer.EndDoc
End Sub

' Main ends in the middle of a document, and another thread wants to print.
Private Sub PrintEnd()
    Printer.Print "Main's, never ended"
    CallNew PrintsLater()
End Sub

Sub PrintsLater()
    Nap 300
    Printer.Print "the worker's"
    Printer.EndDoc
    Check True, ""
    WatchOver
End Sub

' "Please wait": the thread of the form has the lock, and another thread changes and closes the form.
Private Sub Progress()
    Dim i As Long
    For i = 1 To mRounds
        Load FAsk                                                           ' (before the other thread can use it: who does that first has the form)
        SyncLock gGate(1)
            CallNew Works()
            FAsk.Show vbModal
        End SyncLock
    Next
    CheckIs gEvents, 3 * mRounds, "events"
    WatchOver
End Sub

Sub Works()
    Dim i As Long
    Do Until FAsk.Visible: Nap 5: Loop
    For i = 1 To 3: FAsk.txtState.Text = "part " & i: Next
    Unload FAsk
End Sub

' DoEvents in a lock: the program asks for events.
Private Sub EventsInLock()
    Dim i As Long, t As Thread
    HasForm 1, False
    For i = 1 To mRounds
        SyncLock gGate(1)
            Set t = CallNew Uses(1, "round " & i)
            Do Until mCount(1) = i: DoEvents: Loop
        End SyncLock
        t.Wait
    Next
    Check True, ""
    Unload gForm(1)
    WatchOver
End Sub

' A box in a lock: events of others wait until the lock is free.
Private Sub BoxInLock()
    Dim t As Thread
    HasForm 1, False
    DoEvents
    Set t = CallNew Uses(1, "x")
    SyncLock gGate(1)
        CallNew ClosesBox()
        MsgBox "This box closes itself."
        CheckIs mCount(1), 0, "events that came into the lock"
    End SyncLock
    Do While t.Running: DoEvents: Loop
    CheckIs mCount(1), 1, "events after it"
    Unload gForm(1)
    WatchOver
End Sub

Sub ClosesBox()
    Nap 1000
    #If Linux Then
        SendKeys "{ENTER}"
    #Else
        ' (the box gets it also when another program is in front)
        PostMessageW FindWindowW(StrPtr("#32770"), StrPtr("Holds")), 16, 0, 0
    #End If
End Sub

' Paint waits for the lock too, and comes after it.
Private Sub PaintInLock()
    Dim t As Thread, f As FHold, n As Long, i As Long, last As Double
    HasForm 1, False
    Set f = gForm(1)
    DoEvents: Nap 100: DoEvents
    gPaintLocks = True
    For i = 1 To mRounds
        SyncLock gGate(1)
            n = f.Paints
            Set t = CallNew Covers()
            t.Wait
            CheckIs f.Paints, n, "Paint events in the lock"
        End SyncLock
        last = Timer
        Do Until f.Paints > n Or Timer - last > 2: DoEvents: Loop
        Check f.Paints > n, "no Paint after the lock"
    Next
    Unload f
    WatchOver
End Sub

Sub Covers()
    #If Linux Then
        ' (the user makes the window larger: UBE keeps a picture of what was only covered, and there is no Paint for that)
        Dim d As LongPtr
        Static n As Long
        d = XOpenDisplay(0)
        n = n + 1
        XResizeWindow d, gForm(1).hWnd, 300 + 20 * n, 150 + 10 * n
        XCloseDisplay d
    #Else
        InvalidateRect gForm(1).hWnd, 0, 1
    #End If
    Nap 200
End Sub

' What is held back comes in each thread's own order.
Private Sub Order()
    Dim t(1 To 4) As Thread, h As Thread, i As Long, k As Long, last(1 To 4) As Long, s As String
    HasForm 1, False
    HasFormLater
    For i = 1 To 4: Set t(i) = CallNew Numbers(i): Next
    For i = 1 To mRounds
        SyncLock gGate(1)
            gForm(2).txtPlain.Text = "round " & i
        End SyncLock
        DoEvents
    Next
    For i = 1 To 4: Do While t(i).Running: DoEvents: Loop: Next
    For i = 0 To gForm(1).lstAll.ListCount - 1
        s = gForm(1).lstAll.List(i)
        k = Val(Left$(s, 1))
        Check Val(Mid$(s, 3)) = last(k) + 1, "thread " & k & ": " & s & " after " & last(k)
        last(k) = Val(Mid$(s, 3))
    Next
    CheckIs gForm(1).lstAll.ListCount, 200, "lines"
    AtomicExchange mOver, 1
    Unload gForm(1)
    WatchOver
End Sub

Private Sub HasFormLater()
    CallNew HasForm(2, True)
    WaitFor mReady, 2
End Sub

Sub Numbers(ByVal K As Long)
    Dim i As Long
    For i = 1 To 50
        gForm(1).txtPlain.Text = K & " " & i
        gForm(1).lstAll.AddItem K & " " & i
    Next
End Sub

' A Mutex that one event takes and another one gives back is the thread's in between: lent to what the thread waits for, to nobody else.
Private Sub TakeAndGive()
    Dim t As Thread, i As Long
    Set t = CallNew HasForm(1, True)
    CallNew HasForm(2, True)
    WaitFor mReady, 2
    Set gForm(1).Other = gForm(2)
    For i = 1 To mRounds
        gForm(1).txtMutex.Text = "take"
        Check Not gGate(1).TryEnter(0), "the Mutex is free, and the thread of form 1 has it"
        gForm(1).txtCalls.Text = "round " & i
        gForm(1).txtMutex.Text = "give"
        Check gGate(1).TryEnter(0), "the Mutex was not given back"
        gGate(1).Leave
    Next
    Set gForm(1).Other = Nothing
    AtomicExchange mOver, 1
    WatchOver
End Sub

' The thread of a form computes for 14 seconds; another one that has a form too asks for something, and gets it after that.
Private Sub Busy()
    Dim t As Thread
    gStay = 14000
    HasForm 1, False
    Set t = CallNew AsksBusy()
    gForm(1).tmrBusy.Enabled = True
    Do While t.Running: DoEvents: Nap 1: Loop
    Unload gForm(1)
    WatchOver
End Sub

Sub AsksBusy()
    HasForm 2, False
    Nap 1000
    CheckIs gForm(1).Caption, "form 1", "the caption of a form whose thread has computed"
    Unload gForm(2)
End Sub
