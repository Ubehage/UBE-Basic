Attribute VB_Name = "XEvents"
' The queue of messages: what X tells becomes Windows' messages, beside those that are posted, the timers' and the painting.
Option Explicit

Private Declare Function CPoll Lib "libc.so.6" Alias "poll" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function eventfd Lib "libc.so.6" (ByVal Start As Long, ByVal Flags As Long) As Long
Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function sigaction Lib "libc.so.6" (ByVal Number As Long, ByVal NewAction As LongPtr, ByVal OldAction As LongPtr) As Long
Private Declare Function CWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr

Private Const END_WAIT As Long = 2000

Private Type Entry
    hWnd As LongLong
    Msg As Long
    State As Long                 ' X's state of buttons and modifiers, for the keys
    W As LongLong
    L As LongLong
    When As Long
    X As Long                     ' the mouse on the screen
    Y As Long
    Text As Long                  ' of a key: its characters, a number in mTexts
    Stroke As Long                ' of the mouse: it is a pen that is down (Fingers), 0 for none
    Stamp As LongLong             ' of the mouse: X's own time, when the button was pressed; When is when the program came to read it
    Raw As Boolean                ' of the mouse: the window is not known yet; hWnd is the top window
End Type
Public PerThread TouchProc As LongLong   ' Fingers.Asked, 0 when the program has no events of fingers
Public PerThread TouchFd As Long         ' 1 + its connection
Private PerThread mPosted() As Entry
Private PerThread mPostFirst As Long
Private PerThread mPostEnd As Long
Private PerThread mInput() As Entry
Private PerThread mInFirst As Long
Private PerThread mInEnd As Long
Private mLock As LongLong         ' of what follows
Private mGiven() As Entry         ' messages for windows of other threads, until those take them (Claim)
Private mGivenCount As Long
Private mWakers() As Long         ' mWakeFd of every thread that has windows
Private mWakerCount As Long
Private mGivenNo() As LongLong    ' in a program with several such threads: the number of each message in mGiven,
Private mGivenLast As LongLong    ' the last number,
Private mLooked() As LongLong     ' and up to which one each of mWakers has looked
Private PerThread mWakeFd As Long
Private PerThread mTexts(0 To 255) As String
Private PerThread mTextTurn As Long
Private PerThread mQuit As Boolean
Private PerThread mQuitCode As Long

Private Type Clockwork
    hWnd As LongLong
    Id As LongLong
    Proc As LongLong
    Wait As Long
    Due As LongLong
End Type
Private PerThread mTimers() As Clockwork
Private PerThread mTimerCount As Long
Private PerThread mOwnTimer As LongLong     ' numbers for timers without a window

Private PerThread mKeys(0 To 255) As Byte   ' the keys as the program has seen them: 128 down, 1 toggled
Private PerThread mTime As Long             ' of the last message
Private PerThread mSpot(0 To 1) As Long     ' and where the mouse was
Private PerThread mClickWnd As LongLong     ' the last click, for a double one
Private PerThread mClickMsg As Long
Private PerThread mClickTime As LongLong
Private PerThread mClickX As Long
Private PerThread mClickY As Long
Private PerThread mOver As LongLong         ' the window that the mouse was over last
Private PerThread mLeave As LongLong        ' the window that wants to know when the mouse leaves it
Private PerThread mDpi As Long               ' the last that DpiSeen saw
Private PerThread mAway As Boolean          ' it is on a guest here, where that has nothing: the module that the guest is in gets it,
Private PerThread mAwayHeld As Long         ' and so many buttons went down there
Private PerThread mMouseIn As Boolean       ' the mouse is over a window of the program
Public PerThread MouseCheck As Boolean     ' a window was shown, hidden, moved ..., or the capture ended: another one may be below the mouse,
Private PerThread mCheckAt As LongLong      ' which RestingMouse tells at this time (0: since the last message)
Private PerThread mFocusMoved As Boolean    ' X told of the focus,
Private PerFormThread mFocusTurn As Long    ' after which keys and clicks,
Private PerFormThread mTurn As Long         ' and the last number of those
Private PerThread mBackSince As LongLong    ' a minimized window has it since then
Private PerThread mAwaySince As LongLong    ' since when another program has had it, as far as is known; 0: it has not
Private PerThread mHover As LongLong        ' the window that wants to know when the mouse rests, and the place since when
Private PerThread mHoverTime As Long
Private PerThread mHoverX As Long
Private PerThread mHoverY As Long
Private mEnding As Boolean        ' a signal asked the program to end, and the thread that has the forms has not seen it yet
Private mSignal As Long           ' which signal it was
Private mEndFds(0 To 255) As Long ' the mWakers for the signal, which can take no lock
Private PerThread mPartnersAt As LongLong   ' when the components had their turn last (Partners)
Private PerThread mHeld() As LongLong      ' the windows that Turn disabled, in groups with a 0 before each
Private PerThread mHeldCount As Long
Private PerThread mShownAt As LongLong      ' when the drawing went to the screen last
Public PerThread PointerNow As LongLong     ' what SetCursor said last
Public PerThread BoxKeys As LongLong        ' takes the keys of a message box that is open (Boxes.BoxKey); 0: none is
Public PerThread ClipEvent As LongLong      ' gets the events of X that are for the clipboard and for drag and drop (0: nobody)

Public Sub StartEvents()
    Dim i As Long
    ReDim mPosted(0 To 63): ReDim mInput(0 To 63): ReDim mTimers(0 To 15)
    mWakeFd = eventfd(0, 2048)                                            ' EFD_NONBLOCK
    SysLockEnter mLock
    For i = 0 To UBound(mEndFds)
        If mEndFds(i) = 0 Then mEndFds(i) = mWakeFd: Exit For
    Next
    If mWakerCount = 0 Then ReDim mWakers(0 To 7) Else If mWakerCount > UBound(mWakers) Then ReDim Preserve mWakers(0 To mWakerCount * 2)
    If ProjectHomes Then
        If mWakerCount = 0 Then ReDim mLooked(0 To 7) Else If mWakerCount > UBound(mLooked) Then ReDim Preserve mLooked(0 To UBound(mWakers))
        mLooked(mWakerCount) = mGivenLast
    End If
    mWakers(mWakerCount) = mWakeFd
    mWakerCount = mWakerCount + 1
    SysLockLeave mLock
    MessagesProc = AddressOf TakeAll
    JoinPartners AddressOf Turn
    ' (the program that uses a component decides about its end)
    If ServeInstance <> 0 Then Exit Sub
    Catch 1                                                               ' SIGHUP
    Catch 15                                                              ' SIGTERM
End Sub

' What the other modules of the process ask of this one (Partners): 0 to do what waits; 1 how many milliseconds it can wait (-1: no limit), with
' the four descriptors for poll at Place; 2 its windows cannot be used for a while, 3 they can again; 4 its active window, to Place; 5 its window that can
' be used gets the keys (1: it has one); 6 whether the program may end (1: yes; Place: the signal), 7 it ends; 8 one of Embeds' questions.
Private Function Turn(ByVal What As Long, ByVal Place As LongLong) As Long
    Dim n As LongLong, w As WinData
    If Dpy = 0 Then Turn = -1: Exit Function
    Select Case What
    Case 0
        CRead mWakeFd, VarPtr(n), 8
        TakeAll 0, 0, 0
    Case 1
        ReadyToWait Place
        n = HowLong()
        If XLib.XEventsQueued(Dpy, 1) > 0 Then n = 0
        XLib.XFlush Dpy
        Turn = n
    Case 2
        If mHeldCount = 0 Then ReDim mHeld(0 To 15)
        KeepHeld 0
        Set w = Root.FirstKid
        Do Until w Is Nothing
            If w.IsShown And w.Host = 0 Then If Win32.IsWindowEnabled(w.Handle) <> 0 Then KeepHeld w.Handle
            Set w = w.NextKid
        Loop
        For n = mHeldCount - 1 To 0 Step -1
            If mHeld(n) = 0 Then Exit For
            Win32.EnableWindow mHeld(n), 0
        Next
    Case 3
        Do While mHeldCount > 0
            mHeldCount = mHeldCount - 1
            n = mHeld(mHeldCount)
            If n = 0 Then Exit Do
            If Not WinOf(n) Is Nothing Then Win32.EnableWindow n, 1
        Loop
    Case 4
        MemLongLong(Place) = ActiveTop
    Case 5
        Set w = WinOf(ActiveTop)
        If Not w Is Nothing Then If (w.Style And &H8000000) <> 0 Then Set w = Nothing
        If w Is Nothing Then Set w = EnabledTop()
        If Not w Is Nothing Then Activate w, False, True: XActivate w: Turn = 1
    Case 6
        If TellTops(17, Place, 0) Then Turn = 1
    Case 7
        TellTops 22, 1, 0
    Case 8
        Turn = Answer(Place)
    End Select
End Function

Private Sub KeepHeld(ByVal hWnd As LongLong)
    If mHeldCount > UBound(mHeld) Then ReDim Preserve mHeld(0 To mHeldCount * 2)
    mHeld(mHeldCount) = hWnd
    mHeldCount = mHeldCount + 1
End Sub

' DoEvents (SysProc.SysDoEvents).
Private Function TakeAll(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim m(0 To 5) As LongLong
    Do While Take(VarPtr(m(0)), 0, 0, 0, True)
        If MemLong(VarPtr(m(1))) = 18 Then PostQuit m(2): Exit Do         ' WM_QUIT is for the loop that the program waits in
        If IsBoxKey(VarPtr(m(0))) Then
        ElseIf FormMessage <> 0 Then
            ObjDefault FormMessage, VarPtr(m(0)), 0
        Else
            Win32.TranslateMessage VarPtr(m(0))
            Win32.DispatchMessageW VarPtr(m(0))
        End If
    Loop
End Function

' The message M is a key that a message box took. (DoEvents, or another module of the program, may be what takes the messages while it is open.)
Private Function IsBoxKey(ByVal M As LongLong) As Boolean
    If BoxKeys = 0 Or MemLong(M + 8) < 256 Or MemLong(M + 8) > 262 Then Exit Function
    IsBoxKey = ComCall(BoxKeys, -1, M, 0) <> 0
End Function

' ---------------------------------------------------------------- the end that the system wishes

' SIGTERM and SIGHUP ask the forms first (Form_QueryUnload with vbAppTaskManager and vbAppWindows), unless the program ignores the signal.
Private Sub Catch(ByVal Number As Long)
    Dim a(0 To 18) As LongLong                                            ' struct sigaction: the handler, 128 bytes of mask, the flags
    If sigaction(Number, 0, VarPtr(a(0))) <> 0 Then Exit Sub
    If a(0) = EndCatcher And a(0) <> 0 Then EndNext = AddressOf OnSignal      ' (SysInfo asks first)
    If a(0) <> 0 Then Exit Sub
    a(0) = AddressOf OnSignal: a(17) = &H10000000                         ' SA_RESTART
    sigaction Number, VarPtr(a(0)), 0
End Sub

' Without a window nobody can be asked and the program ends. When it does not come to asking the forms within END_WAIT it ends too, and so it does
' when it still runs so long after all of them are gone. A second signal ends it at once. What the forms' events do has all the time that it needs.
' (The handler, at any place in the program: nothing here may take a lock or memory, so no array. See SysLin.SysEndIn.)
Private Sub OnSignal(ByVal Number As Long)
    Dim one As LongLong, i As Long, e As Long
    If EndState <> 0 Or Not XServer.HasTops() Then SysEndNow Number: Exit Sub
    e = SysErrno
    EndState = 1
    mSignal = Number
    mEnding = True
    SysEndIn Number, END_WAIT
    one = 1
    For i = 0 To UBound(mEndFds)
        If mEndFds(i) <> 0 Then CWrite mEndFds(i), VarPtr(one), 8
    Next
    SysErrno = e
End Sub

' This thread is the one that asks: it has the forms, or the program has none.
Private Function AsksForms() As Boolean
    AsksForms = True
    If FormLoop <> 0 Then AsksForms = (ComCall(FormLoop, -1, -2, 0, 0) <> 0)
End Function

Private Sub AskEnd()
    Dim p As LongLong, rc As Long
    mEnding = False
    ' (each thread that has forms hears the signal, and one asks)
    If ProjectCarried Then If AtomicCompareExchange(EndState, 2, 1) <> 1 Then Exit Sub
    EndState = 2
    SysEndIn 0, 0
    If Not TellTops(17, mSignal, 0) Then EndState = 0: Exit Sub           ' WM_QUERYENDSESSION
    If ProjectCarried Then
        ' (the forms of each other thread are asked there; one that does not come to it in time ends the program, as above)
        SysEndIn mSignal, END_WAIT
        If Not AskHomes(AddressOf HomeEnds, 17) Then SysEndIn 0, 0: EndState = 0: Exit Sub
        SysEndIn 0, 0
    End If
    p = NextPartner(0)
    Do While p <> 0
        If AskPartner(p, 6, mSignal) = 0 Then EndState = 0: Exit Sub
        p = NextPartner(p)
    Loop
    EndState = 3
    p = NextPartner(0)
    Do While p <> 0
        rc = AskPartner(p, 7, 0)
        p = NextPartner(p)
    Loop
    TellTops 22, 1, 0                                                     ' WM_ENDSESSION
    If ProjectCarried Then
        ' (the other threads unload theirs meanwhile; what they do still has its time)
        If Not CarryAtEnd() Then SysEndIn mSignal, END_WAIT
    Else
        SysEndIn mSignal, END_WAIT
    End If
End Sub

' (Win32.EndWindows)
Public Sub EndHome(ByVal What As LongLong)
    If What = 0 Then TellTops 22, 1, 0 Else SysEndIn mSignal, END_WAIT
End Sub

' (Carry.AskHomes) The top windows of this thread get the message at Frame + 8.
Private Function HomeEnds(ByVal Block As LongLong, ByVal Frame As LongLong) As Long
    ' (it has come to it: its events have all the time that they need, and the next one has to come to it again)
    SysEndIn 0, 0
    If Dpy <> 0 Then If Not TellTops(17, mSignal, 0) Then MemLongLong(Frame + 16) = 0
    SysEndIn mSignal, END_WAIT
End Function

' False when one of the top windows answers 0.
Private Function TellTops(ByVal Msg As Long, ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim h() As LongLong, n As Long, i As Long, w As WinData
    Set w = Root.FirstKid
    Do Until w Is Nothing
        If w.Host = 0 Then
            ReDim Preserve h(0 To n)
            h(n) = w.Handle: n = n + 1
        End If
        Set w = w.NextKid
    Loop
    TellTops = True
    For i = 0 To n - 1
        Set w = WinOf(h(i))
        If Not w Is Nothing Then If SendTo(w, Msg, A, B) = 0 And Msg = 17 Then TellTops = False: Exit Function
    Next
End Function

' What wakes the thread when it waits.
Public Function WakeFd() As Long
    WakeFd = mWakeFd
End Function

' This thread's next wait ends at once.
Public Sub WakeUp()
    Dim one As LongLong
    one = 1
    CWrite mWakeFd, VarPtr(one), 8
End Sub

' ---------------------------------------------------------------- posted messages

Private Sub Append(Q() As Entry, ByRef First As Long, ByRef Last As Long, E As Entry)
    Dim i As Long
    If Last > UBound(Q) Then
        If First > 0 Then
            For i = First To Last - 1: Q(i - First) = Q(i): Next
            Last = Last - First: First = 0
        Else
            ReDim Preserve Q(0 To Last * 2 + 1)
        End If
    End If
    Q(Last) = E
    If ProjectHomes Then
        If E.Msg >= 256 And E.Msg <= 526 Then
            mTurn = mTurn + 1
            If E.Raw Then Q(Last).Text = mTurn Else Q(Last).Stroke = mTurn
        End If
    End If
    Last = Last + 1
End Sub

Public Function Post(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As Boolean
    Dim e As Entry
    e.hWnd = hWnd: e.Msg = Msg: e.W = W: e.L = L
    e.When = Clock()
    If hWnd <> 0 Then If Not IsKnown(hWnd) Then Post = PostAway(e): Exit Function
    Append mPosted, mPostFirst, mPostEnd, e
    WakeUp
    Post = True
End Function

' It is a window of this thread, here or in another module (Embeds).
Private Function IsKnown(ByVal hWnd As LongLong) As Boolean
    IsKnown = Not WinOf(hWnd) Is Nothing
    If Not IsKnown Then IsKnown = AskOwner(AskIs, hWnd)
End Function

' The state of the keys as the module knows it that got the last one: 256 bytes at P. (The mouse is this module's own.)
Public Sub KeysThere(ByVal P As LongLong, ByVal Number As Long, ByVal Text As LongLong)
    MemCopy VarPtr(mKeys(8)), P + 8, 248
    If Number > 0 And Number < 256 Then mTexts(Number) = Win32.Utf16At(Text)
End Sub

' The window is none of this thread's: every other thread that has windows is woken, and the one that has this one takes the message.
Private Function PostAway(E As Entry) As Boolean
    Dim i As Long, one As LongLong
#If LockCheck Then
    ' (A ring comes under Carry's lock. This one is below it: nothing but memory is used under it.)
    Dim was As LongLong
    was = LocksAside()
#End If
    one = 1
    SysLockEnter mLock
    For i = 0 To mWakerCount - 1
        If mWakers(i) <> mWakeFd Then PostAway = True
    Next
    If PostAway Then
        If mGivenCount = 0 Then ReDim mGiven(0 To 15) Else If mGivenCount > UBound(mGiven) Then ReDim Preserve mGiven(0 To mGivenCount * 2)
        If ProjectHomes Then
            If mGivenCount = 0 Then ReDim mGivenNo(0 To 15) Else If mGivenCount > UBound(mGivenNo) Then ReDim Preserve mGivenNo(0 To UBound(mGiven))
            mGivenLast = mGivenLast + 1
            mGivenNo(mGivenCount) = mGivenLast
        End If
        mGiven(mGivenCount) = E
        mGivenCount = mGivenCount + 1
        For i = 0 To mWakerCount - 1
            If mWakers(i) <> mWakeFd Then CWrite mWakers(i), VarPtr(one), 8
        Next
    End If
    SysLockLeave mLock
#If LockCheck Then
    LocksBack was
#End If
End Function

' Takes what other threads posted to windows of this one. What no thread took that has windows was for a window that is gone: in a program with several such threads that
' is known once each has looked, however long one of them computes; in others nobody took it in 10 seconds.
Private Sub Claim()
    Dim i As Long, k As Long, now As Long, seen As LongLong
    If ProjectHomes Then
        SysLockEnter mLock
        seen = mGivenLast
        For i = 0 To mWakerCount - 1
            If mWakers(i) = mWakeFd Then mLooked(i) = mGivenLast
            If mLooked(i) < seen Then seen = mLooked(i)
        Next
        For i = 0 To mGivenCount - 1
            If Not WinOf(mGiven(i).hWnd) Is Nothing Then
                Append mPosted, mPostFirst, mPostEnd, mGiven(i)
            ElseIf mGivenNo(i) > seen Then
                If k < i Then mGiven(k) = mGiven(i): mGivenNo(k) = mGivenNo(i)
                k = k + 1
            End If
        Next
        mGivenCount = k
        SysLockLeave mLock
    Else
        now = Clock()
        SysLockEnter mLock
        For i = 0 To mGivenCount - 1
            If Not WinOf(mGiven(i).hWnd) Is Nothing Then
                Append mPosted, mPostFirst, mPostEnd, mGiven(i)
            ElseIf Abs(CLngLng(now) - mGiven(i).When) < 10000 Then
                If k < i Then mGiven(k) = mGiven(i)
                k = k + 1
            End If
        Next
        mGivenCount = k
        SysLockLeave mLock
    End If
End Sub

' A thread that had windows ends (XEnd.cls).
Public Sub WakerGone(ByVal Fd As Long)
    Dim i As Long
    LeavePartners
    SysLockEnter mLock
    For i = 0 To mWakerCount - 1
        If mWakers(i) = Fd Then
            mWakerCount = mWakerCount - 1
            mWakers(i) = mWakers(mWakerCount)
            If ProjectHomes Then mLooked(i) = mLooked(mWakerCount)
            Exit For
        End If
    Next
    For i = 0 To UBound(mEndFds)
        If mEndFds(i) = Fd Then
            mEndFds(i) = 0
            If ProjectHomes Then mEndFds(i) = NotListed()
            Exit For
        End If
    Next
    SysLockLeave mLock
End Sub

' (Under mLock.) One of mWakers that found no room in mEndFds; 0: there is none.
Private Function NotListed() As Long
    Dim i As Long, k As Long
    If mWakerCount <= UBound(mEndFds) Then Exit Function
    For i = 0 To mWakerCount - 1
        For k = 0 To UBound(mEndFds)
            If mEndFds(k) = mWakers(i) Then Exit For
        Next
        If k > UBound(mEndFds) Then NotListed = mWakers(i): Exit Function
    Next
End Function

Public Sub PostQuit(ByVal Code As Long)
    mQuit = True: mQuitCode = Code
End Sub

Public Function Clock() As Long
    Clock = SysMilliseconds() And &H7FFFFFFF
End Function

Public Function LastWhen() As Long
    LastWhen = mTime
End Function

' ---------------------------------------------------------------- timers

Private Const HOVER_CLOCK As LongLong = 1431655766   ' numbers of timers that no program uses: the mouse rests; the user pulls a window
Private Const PULL_CLOCK As LongLong = 1431655767

Public Function StartClock(ByVal hWnd As LongLong, ByVal Id As LongLong, ByVal Wait As Long, ByVal Proc As LongLong) As LongLong
    Dim i As Long
    XStart
    If Wait < 10 Then Wait = 10
    If hWnd = 0 Then
        i = mTimerCount
        If Id <> 0 Then i = FindClock(0, Id)
        If i = mTimerCount Then mOwnTimer = mOwnTimer + 1: Id = mOwnTimer
    Else
        i = FindClock(hWnd, Id)
    End If
    If i > UBound(mTimers) Then ReDim Preserve mTimers(0 To i * 2 + 1)
    If i = mTimerCount Then mTimerCount = i + 1
    mTimers(i).hWnd = hWnd: mTimers(i).Id = Id: mTimers(i).Proc = Proc: mTimers(i).Wait = Wait
    mTimers(i).Due = SysMilliseconds() + Wait
    StartClock = IIf(Id = 0, 1, Id)
End Function

Private Function FindClock(ByVal hWnd As LongLong, ByVal Id As LongLong) As Long
    For FindClock = 0 To mTimerCount - 1
        If mTimers(FindClock).hWnd = hWnd And mTimers(FindClock).Id = Id Then Exit Function
    Next
End Function

Public Function StopClock(ByVal hWnd As LongLong, ByVal Id As LongLong) As Boolean
    Dim i As Long
    i = FindClock(hWnd, Id)
    If i < mTimerCount Then DropClock i: StopClock = True
End Function

Private Sub DropClock(ByVal i As Long)
    mTimerCount = mTimerCount - 1
    mTimers(i) = mTimers(mTimerCount)
End Sub

' The timer that has been due the longest, -1 for none.
Private Function DueClock() As Long
    Dim i As Long, now As LongLong, best As LongLong
    DueClock = -1
    If mTimerCount = 0 Then Exit Function
    now = SysMilliseconds()
    best = now + 1
    For i = 0 To mTimerCount - 1
        If mTimers(i).Due < best Then best = mTimers(i).Due: DueClock = i
    Next
End Function

' A window is gone: nothing comes for it any more.
Public Sub ForgetWindow(ByVal hWnd As LongLong)
    Dim i As Long
    For i = mTimerCount - 1 To 0 Step -1
        If mTimers(i).hWnd = hWnd Then DropClock i
    Next
    If mLeave = hWnd Then mLeave = 0
    If mOver = hWnd Then mOver = 0
    If mHover = hWnd Then mHover = 0
    If mClickWnd = hWnd Then mClickWnd = 0
End Sub

' ---------------------------------------------------------------- taking a message

' PeekMessage. P is a MSG: window 0, message 8, wParam 16, lParam 24, time 32, place 36, and in the last 4 bytes the number of a key's text.
Public Function Take(ByVal P As LongLong, ByVal hWnd As LongLong, ByVal First As Long, ByVal Last As Long, ByVal Removes As Boolean) As Boolean
    Dim i As Long, e As Entry, w As WinData, found As Boolean, now As LongLong
    If Dpy = 0 Then Exit Function
    If First = 0 And Last = 0 Then Last = &H7FFFFFFF
    If WatchFd <> 0 Then ObjDefault WatchProc, 0, 0
    If mEnding Then If AsksForms() Then AskEnd
    now = SysMilliseconds()
    If now - mShownAt >= 15 Then ShowDrawn: mShownAt = now
    ' the components, also while this loop has something to do all the time
    If hWnd = 0 And Removes And Last = &H7FFFFFFF And now - mPartnersAt >= 15 Then
        mPartnersAt = now
        If NextPartner(0) <> 0 Then PartnersTurn 0, 0, 0
    End If
    ReadX
    ' those that were posted
    If mGivenCount > 0 Then Claim
    i = mPostFirst
    Do While i < mPostEnd
        If Fits(mPosted(i), hWnd, First, Last) Then
            e = mPosted(i)
            found = True
            If Removes Then RemoveAt mPosted, mPostFirst, mPostEnd, i
            Exit Do
        End If
        i = i + 1
    Loop
    If found Then
        If e.hWnd <> 0 And Removes Then If Not IsKnown(e.hWnd) Then Take = Take(P, hWnd, First, Last, True): Exit Function
        Give P, e, Removes
        Take = True
        Exit Function
    End If
    ' keys and the mouse
    If MouseCheck Then If RestingIn(SysMilliseconds()) = 0 Then RestingMouse
    i = mInFirst
    Do While i < mInEnd
        If mInput(i).Raw Then
            e = mInput(i)
            If Not FindTarget(e, Removes) Then
                If i < mInEnd Then RemoveAt mInput, mInFirst, mInEnd, i
            ElseIf Fits(e, hWnd, First, Last) Then
                If Removes Then RemoveAt mInput, mInFirst, mInEnd, i
                If MouseSeen(e, Removes) Then Give P, e, Removes: Take = True: Exit Function
                If Not Removes Then Exit Do
            Else
                i = i + 1
            End If
        Else
            If mInput(i).Msg >= 256 And mInput(i).Msg <= 264 Then
                If ProjectHomes Then
                    If mFocusMoved And mInput(i).Stamp <> ActiveTop And mInput(i).Stroke > mFocusTurn Then
                        ' it was typed after the focus moved, and for that window: that comes first
                        If Not InputBefore() Then
                            If FocusCheck(now) > 0 Then Exit Do
                            Take = Take(P, hWnd, First, Last, Removes)
                            Exit Function
                        End If
                    End If
                End If
                ' a key goes to the window that has the focus now
                mInput(i).hWnd = IIf(FocusWnd <> 0, FocusWnd, ActiveTop)
            End If
            If mInput(i).hWnd = 0 Then
                RemoveAt mInput, mInFirst, mInEnd, i
            ElseIf Fits(mInput(i), hWnd, First, Last) Then
                e = mInput(i)
                If Removes Then RemoveAt mInput, mInFirst, mInEnd, i
                If e.Msg >= 256 And e.Msg <= 261 And Removes Then KeySeen e
                Give P, e, Removes
                Take = True
                Exit Function
            Else
                i = i + 1
            End If
        End If
    Loop
    If mQuit Then
        e.hWnd = 0: e.Msg = 18: e.W = mQuitCode: e.L = 0: e.When = Clock()
        If Removes Then mQuit = False
        Give P, e, Removes
        Take = True
        Exit Function
    End If
    If mFocusMoved Then FocusCheck now
    CheckPlaces
    ' painting
    Do While PaintsWait
        If First > 15 Or Last < 15 Then Exit Do
        If hWnd = 0 Then Set w = NextToPaint(Root) Else Set w = NextToPaint(WinOf(hWnd))
        If w Is Nothing Then
            If hWnd = 0 Then PaintsWait = False
            Exit Do
        End If
        If w.Dirty Is Nothing Then
            PaintFrame w
        ElseIf w.Dirty.Count = 0 Then
            PaintFrame w
        Else
            e.hWnd = w.Handle: e.Msg = 15: e.W = 0: e.L = 0: e.When = Clock()
            Give P, e, Removes
            Take = True
            Exit Function
        End If
    Loop
    i = DueClock()
    If i >= 0 Then
        e.hWnd = mTimers(i).hWnd: e.Msg = 275: e.W = mTimers(i).Id: e.L = mTimers(i).Proc: e.When = Clock()
        If Fits(e, hWnd, First, Last) Then
            If Removes Then
                mTimers(i).Due = mTimers(i).Due + mTimers(i).Wait
                If mTimers(i).Due < now Then mTimers(i).Due = now + mTimers(i).Wait      ' (one tick for all that were missed)
            End If
            Give P, e, Removes
            Take = True
        End If
    End If
End Function

Private Function Fits(E As Entry, ByVal hWnd As LongLong, ByVal First As Long, ByVal Last As Long) As Boolean
    If E.Msg < First Or E.Msg > Last Then Exit Function
    If hWnd = 0 Or E.hWnd = hWnd Then Fits = True: Exit Function
    If hWnd = -1 Then Fits = E.hWnd = 0: Exit Function
    Fits = IsInside(WinOf(hWnd), WinOf(E.hWnd))
End Function

Private Sub RemoveAt(Q() As Entry, ByRef First As Long, ByRef Last As Long, ByVal i As Long)
    Dim k As Long
    For k = i To First + 1 Step -1: Q(k) = Q(k - 1): Next
    First = First + 1
    If First = Last Then First = 0: Last = 0
End Sub

Private Sub Give(ByVal P As LongLong, E As Entry, ByVal Removes As Boolean)
    If P <> 0 Then
        If E.Msg < 256 Or E.Msg > 526 Then E.X = mSpot(0): E.Y = mSpot(1)
        MemLongLong(P) = E.hWnd
        MemLongLong(P + 8) = E.Msg
        MemLongLong(P + 16) = E.W: MemLongLong(P + 24) = E.L
        MemLong(P + 32) = E.When: MemLong(P + 36) = E.X: MemLong(P + 40) = E.Y: MemLong(P + 44) = E.Text
    End If
    If Removes Then
        mTime = E.When
        If E.Msg >= 512 And E.Msg <= 526 Then mSpot(0) = E.X: mSpot(1) = E.Y
        If mHover <> 0 Then
            If mOver <> mHover And CaptureWnd <> mHover Then
                HoverEnd
            ElseIf Abs(mSpot(0) - mHoverX) > 4 Or Abs(mSpot(1) - mHoverY) > 4 Or (E.Msg >= 513 And E.Msg <= 526) Then
                HoverStart
            End If
        End If
        Select Case E.Msg
        Case 161, 164, 167, 513, 516, 519, 523                              ' a button went down
            If BarProc <> 0 Then CallProc BarProc, 0, BAR_KEYOFF, 0, 0
        End Select
    End If
End Sub

' Until there may be a message.
Public Sub WaitForMessage()
    Dim wait As Long
    If Dpy = 0 Then Exit Sub
    wait = HowLong()
    If wait <> 0 Then WaitForX wait
End Sub

' The same for at most Milliseconds. Not All: messages, keys and clicks that are there already, and timers, do not count.
Public Sub WaitForNew(ByVal Milliseconds As Long, ByVal All As Boolean)
    Dim wait As Long
    If Dpy = 0 Then Exit Sub
    If All Then
        wait = HowLong()
        If wait < 0 Or wait > Milliseconds Then wait = Milliseconds
    Else
        ShowDrawn
        mShownAt = SysMilliseconds()
        If PaintsWait Then Exit Sub
        wait = Milliseconds
    End If
    If wait <> 0 Then WaitForX wait
End Sub

' How many milliseconds nothing is to be done unless something comes in, -1: for ever.
Private Function HowLong() As Long
    Dim i As Long, wait As LongLong, now As LongLong, n As LongLong
    ShowDrawn
    mShownAt = SysMilliseconds()
    If mPostFirst < mPostEnd Or mInFirst < mInEnd Or mQuit Or PaintsWait Then Exit Function
    now = mShownAt
    wait = -1
    If MouseCheck Then wait = RestingIn(now): If wait = 0 Then Exit Function
    For i = 0 To mTimerCount - 1
        If wait < 0 Or mTimers(i).Due - now < wait Then wait = IIf(mTimers(i).Due < now, 0, mTimers(i).Due - now)
    Next
    If mFocusMoved Then
        n = FocusCheck(now)
        If mPostFirst < mPostEnd Or PaintsWait Then Exit Function
        If n > 0 And (wait < 0 Or n < wait) Then wait = n
    End If
    n = NextCheck(now)
    If n >= 0 And (wait < 0 Or n < wait) Then wait = n
    If wait > &H7FFFFFFF Then wait = &H7FFFFFFF
    HowLong = wait
End Function

' The descriptors that tell of something, as four entries for poll at F.
Private Sub ReadyToWait(ByVal F As LongLong)
    MemLong(F) = XLib.XConnectionNumber(Dpy): MemLong(F + 4) = 1          ' POLLIN
    MemLong(F + 8) = mWakeFd: MemLong(F + 12) = 1
    MemLong(F + 16) = WatchFd - 1: MemLong(F + 20) = 1                    ' (-1: none)
    MemLong(F + 24) = TouchFd - 1: MemLong(F + 28) = 1
End Sub

' Until X has something, there is a notice for SysInfo, another thread posted a message, or Milliseconds (-1: no limit) are over; or a component
' had something to do, which it did.
Public Sub WaitForX(ByVal Milliseconds As Long)
    Dim f(0 To 31) As LongLong, n As LongLong, p As LongLong, count As Long, k As Long, most As Long
    XLib.XFlush Dpy
    If XLib.XEventsQueued(Dpy, 1) > 0 Then Exit Sub                       ' QueuedAfterReading
    ReadyToWait VarPtr(f(0))
    count = 1
    p = NextPartner(0)
    Do While p <> 0 And count < 8
        k = AskPartner(p, 1, VarPtr(f(4 * count)))
        If k = 0 Then PartnersTurn 0, 0, 0: Exit Sub
        If k > 0 Then If Milliseconds < 0 Or k < Milliseconds Then Milliseconds = k: most = 1
        count = count + 1
        p = NextPartner(p)
    Loop
    k = CPoll(VarPtr(f(0)), 4 * count, Milliseconds)
    If count > 1 Then
        If k = 0 And most <> 0 Then PartnersTurn 0, 0, 0
        For k = 4 To 4 * count - 1
            If (MemLong(VarPtr(f(k)) + 4) And &HFFFF0000) <> 0 Then PartnersTurn 0, 0, 0: Exit For
        Next
    End If
    CRead mWakeFd, VarPtr(n), 8
    If (MemLong(VarPtr(f(0)) + 4) And &H180000) <> 0 Then SysExit 1        ' (POLLERR, POLLHUP: the X server has gone)
End Sub

' ---------------------------------------------------------------- what X tells

Public Sub ReadX()
    Dim e(0 To 23) As LongLong, p As LongLong, w As WinData, i As Entry, r As RectList
    p = VarPtr(e(0))
    If TouchProc <> 0 Then CallProc TouchProc, 0, 0, 0, 0
    Do While XLib.XPending(Dpy) > 0
        XLib.XNextEvent Dpy, p
        If XLib.XFilterEvent(p, 0) <> 0 Then
            If MemLong(p) = 2 Then DeadKey p
            TellComposition
        Else
            Set w = WinOf(e(4))
            If w Is Nothing Then
                If MemLong(p) = 34 Then XLib.XRefreshKeyboardMapping p     ' MappingNotify
                If (MemLong(p) = 22 Or MemLong(p) = ScreenEvent) And e(4) = RootWnd Then ScreensMoved
                If [@Handled]("Form", "DpiChanged") Then
                    If MemLong(p) = 28 And e(4) = RootWnd And e(5) = 23 Then DpiSeen       ' XA_RESOURCE_MANAGER
                End If
                If ClipEvent <> 0 Then CallProc ClipEvent, 0, MemLong(p), p, 0
            Else
                Select Case MemLong(p)
                Case 2, 3: KeyEvent p, w
                Case 4, 5
                    LastTime = e(7)
                    If TouchProc <> 0 Then CallProc TouchProc, 0, 1, 0, 0
                    ButtonEvent p, w
                Case 6                                                     ' MotionNotify
                    LastTime = e(7)
                    mMouseIn = True
                    MouseInput p, w, 512, 0
                Case 7                                                     ' EnterNotify
                    If MemLong(p + 80) <> 0 Then
                        ' a grab begins or ends
                    ElseIf mMouseIn And MemLong(p + 84) = 2 Then
                        MouseCheck = True                                  ' (a window of the library's own on w is gone: the mouse was in w all the time)
                    Else
                        MouseInput p, w, 512, 0
                    End If
                    mMouseIn = True
                Case 8
                    If MemLong(p + 80) = 0 And (MemLong(p + 84) <> 2 Or IntoGuest(w, p)) Then mMouseIn = False: MouseInput p, w, 675, 0      ' LeaveNotify
                Case 9
                    If w.Input <> 0 Then XLib.XSetICFocus w.Input
                    If ProjectHomes Then If Not mFocusMoved Then mTurn = mTurn + 1: mFocusTurn = mTurn
                    mFocusMoved = True
                Case 10
                    SettleComposition
                    If w.Input <> 0 Then XLib.XUnsetICFocus w.Input
                    If ProjectHomes Then If Not mFocusMoved Then mTurn = mTurn + 1: mFocusTurn = mTurn
                    mFocusMoved = True
                Case 12                                                    ' Expose
                    SheetAgain w, MemLong(p + 40), MemLong(p + 44), MemLong(p + 48), MemLong(p + 52)
                    Set w = TopOf(w)
                    If w.Host <> 0 Then If Not w.Shape Is Nothing Then AskOwner AskShow, w.Host
                Case 18: If w.IsTop Then w.ToCheck = True                  ' UnmapNotify
                Case 22: If w.IsTop Then PlaceEvent w                      ' ConfigureNotify
                Case 21: If w.IsTop Then w.ToCheck = True
                Case 28                                                    ' PropertyNotify
                    If e(5) = Atom(NetFrame) Then NewFrame w
                    If e(5) = Atom(NetState) Then w.ToCheck = True
                    If ClipEvent <> 0 Then CallProc ClipEvent, 0, 28, p, 0
                Case 33                                                    ' ClientMessage
                    If e(5) = Atom(WmProtocols) And e(7) = Atom(WmDelete) Then
                        If (w.Style And &H8000000) = 0 Then Post w.Handle, 274, &HF060&, 0      ' WM_SYSCOMMAND, SC_CLOSE
                    ElseIf e(5) = Atom(WmProtocols) And e(7) = Atom(NetPing) Then
                        e(4) = RootWnd
                        XLib.XSendEvent Dpy, RootWnd, 0, &H180000, p
                    ElseIf e(5) = Atom(UbeData) Then
                        If [@Handled]("Form", "DataReceived") Then DataHere w, e(7), e(8), e(9), e(10)
                    ElseIf ClipEvent <> 0 Then
                        CallProc ClipEvent, 0, 33, p, 0
                    End If
                Case Else
                    If ClipEvent <> 0 Then CallProc ClipEvent, 0, MemLong(p), p, 0
                End Select
            End If
        End If
    Loop
End Sub

' Another program's data stand in a property of w (OtherWindows.SendBytes): they are taken, and its form gets WM_COPYDATA. The number has two halves.
Private Sub DataHere(ByVal w As WinData, ByVal Prop As LongLong, ByVal Low As LongLong, ByVal High As LongLong, ByVal Bytes As LongLong)
    Dim p As LongLong, at As LongLong, kind As LongLong, form As Long, n As LongLong, after As LongLong, data As LongLong
    If Bytes < 0 Or Bytes > &H7FFFFFFF Then Exit Sub
    p = MemAlloc(24 + Bytes + 8)
    MemLong(p) = MemLong(VarPtr(Low)): MemLong(p + 4) = MemLong(VarPtr(High))
    MemLongLong(p + 8) = Bytes: MemLongLong(p + 16) = p + 24
    Do
        data = 0
        If XLib.XGetWindowProperty(Dpy, w.Handle, Prop, at \ 4, 65536, 1, 0, kind, form, n, after, data) <> 0 Then Exit Do      ' (the last part takes it away)
        If data <> 0 Then
            If form = 8 And at + n <= Bytes Then MemCopy p + 24 + at, data, n
            XLib.XFree data
        End If
        at = at + n
    Loop While after > 0 And n > 0
    XLib.XFlush Dpy
    If at = Bytes Then Post w.Handle, 74, -1, p Else MemFree p
End Sub

' Xft.dpi of the user's settings may be another one now.
Private Sub DpiSeen()
    Dim w As WinData, n As Long
    n = DpiNow()
    If n = 0 Or n = mDpi Then Exit Sub
    If mDpi = 0 And n = ScreenDots Then mDpi = n: Exit Sub
    mDpi = n
    Set w = Root.FirstKid
    Do Until w Is Nothing
        Post w.Handle, 736, n * 65537, 0                                   ' WM_DPICHANGED
        Set w = w.NextKid
    Loop
End Sub

' The screen got another size, or monitors came or went.
Private Sub ScreensMoved()
    Dim w As WinData
    XLib.XSync Dpy, 0
    If Not ReadScreens(False) Then Exit Sub                                 ' (both events tell of the same change)
    Set w = Root.FirstKid
    Do Until w Is Nothing
        Post w.Handle, 126, 32, ScreenWide() + ScreenHigh() * 65536^        ' WM_DISPLAYCHANGE
        Set w = w.NextKid
    Loop
End Sub

' Where a thread can wait while the user goes on: keys and clicks that came before the focus moved are still in the queue. They belong to the window that had it then, and it
' keeps it until they are taken. (Their number: of a key in Stroke, and Stamp is the top window that it was typed for; of the mouse in Text.)
Private Function InputBefore() As Boolean
    Dim i As Long
    For i = mInFirst To mInEnd - 1
        If IIf(mInput(i).Raw, mInput(i).Text, mInput(i).Stroke) > mFocusTurn Then Exit Function
        If mInput(i).Msg <> 512 And mInput(i).Msg <> 675 Then InputBefore = True: Exit Function       ' (WM_MOUSEMOVE, WM_MOUSELEAVE)
    Next
End Function

' X told that the focus moved. What counts is where it is once all is quiet: the window manager's answers to earlier wishes of the program
' still come in between. Gives how long to wait until that is known, 0 for done.
Private Function FocusCheck(ByVal Now As LongLong) As LongLong
    Dim h As LongLong, r As Long, w As WinData
    If ProjectHomes Then If InputBefore() Then FocusCheck = 1: Exit Function
    If Now < FocusAsked + 200 Then FocusCheck = FocusAsked + 200 - Now: Exit Function
    XLib.XGetInputFocus Dpy, h, r
    Set w = WinOf(h)
    If w Is Nothing Then
        ' (for a moment it is nowhere when it moves from one window to another)
        If mAwaySince = 0 Then mAwaySince = Now
        If Now < mAwaySince + 60 Then FocusCheck = mAwaySince + 60 - Now: Exit Function
        mFocusMoved = False: mAwaySince = 0: mBackSince = 0
        If ActiveTop <> 0 Then FocusGone
    Else
        Set w = TopOf(w)
        If (w.Style And &H20000000) <> 0 Then
            ' it was minimized: it has the keys before the program has heard that it is back, and a minimized window takes no focus
            w.ToCheck = False
            CheckPlace w
            If mBackSince = 0 Then mBackSince = Now
            If w.Handle <> 0 And (w.Style And &H20000000) <> 0 And Now < mBackSince + 500 Then FocusCheck = 30: Exit Function
        End If
        mFocusMoved = False: mAwaySince = 0: mBackSince = 0
        If w.Handle <> 0 Then TopFocused w
    End If
End Function

' The user (or the window manager) gave a top window the keys.
Private Sub TopFocused(ByVal w As WinData)
    Dim a As WinData, p As LongLong
    If (w.Style And &H8000000) <> 0 Then
        ' disabled by a modal form or a box: that one has them, here or in a component
        Set a = WinOf(ActiveTop)
        If Not a Is Nothing Then If (a.Style And &H8000000) <> 0 Then Set a = Nothing
        If a Is Nothing Then Set a = EnabledTop()
        If Not a Is Nothing Then
            ' (the window manager minimized it with its owner, but leaves it to the program to bring it back; a minimized window takes no focus)
            If (a.Style And &H20000000) <> 0 Then ShowAs a, 9: If a.Handle = 0 Then Exit Sub
            Activate a, False, True
            XActivate a
            Exit Sub
        End If
        p = NextPartner(0)
        Do While p <> 0
            If AskPartner(p, 5, 0) = 1 Then Exit Sub
            p = NextPartner(p)
        Loop
    Else
        Activate w, False, True
    End If
End Sub

Private Function EnabledTop() As WinData
    Set EnabledTop = Root.FirstKid
    Do Until EnabledTop Is Nothing
        If (EnabledTop.Style And &H18000000) = &H10000000 And EnabledTop.Managed Then Exit Function
        Set EnabledTop = EnabledTop.NextKid
    Loop
End Function

' The focus has left, and no window of the program got it.
Private Sub FocusGone()
    If BarProc <> 0 Then CallProc BarProc, 0, BAR_CANCEL, 0, 0
    NobodyActive
    Dim i As Long
    For i = 0 To 255: mKeys(i) = mKeys(i) And 1: Next
End Sub

' X lost what stood in a window.
Private Sub SheetAgain(ByVal w As WinData, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long)
    Dim px As Long, py As Long, s As WinData
    Set s = PlaceOn(w, px, py)
    If w.IsTop Then px = 0: py = 0
    If s.Todo Is Nothing Then Set s.Todo = New RectList
    s.Todo.Add px + X, py + Y, px + X + Wide, py + Y + High
End Sub

' ---------------------------------------------------------------- places that others give a window

Private Sub PlaceEvent(ByVal w As WinData)
    w.ToCheck = True
End Sub

' How long until a place has to be compared with X's; -1: none.
Private Function NextCheck(ByVal Now As LongLong) As LongLong
    Dim w As WinData, t As LongLong
    NextCheck = -1
    Set w = Root.FirstKid
    Do Until w Is Nothing
        If w.ToCheck Then
            t = w.AskedAt + 150 - Now
            If t < 0 Then t = 0
            If NextCheck < 0 Or t < NextCheck Then NextCheck = t
        End If
        Set w = w.NextKid
    Loop
End Function

' What the window manager made of the windows becomes theirs. For a moment after a wish of the program nothing is taken over: the answers to
' earlier wishes still come then.
Private Sub CheckPlaces()
    Dim w As WinData, now As LongLong, nx As WinData
    now = SysMilliseconds()
    Set w = Root.FirstKid
    Do Until w Is Nothing
        Set nx = w.NextKid
        If w.ToCheck Then
            If now >= w.AskedAt + 150 Then
                w.ToCheck = False
                If w.AtMapped And w.Managed Then CheckPlace w: Exit Sub     ' (its handlers may have changed the list)
            End If
        End If
        Set w = nx
    Loop
End Sub

Private Sub CheckPlace(ByVal w As WinData)
    Dim v() As LongLong, n As Long, i As Long, state As Long, r As LongLong, x As Long, y As Long, ww As Long, hh As Long, b As Long, d As Long, flags As Long
    Dim wide As Boolean, high As Boolean
    n = ReadLongs(w.Handle, Atom(NetState), v)
    For i = 0 To n - 1
        If v(i) = Atom(NetHidden) Then state = &H20000000
        If v(i) = Atom(NetWide) Then wide = True
        If v(i) = Atom(NetHigh) Then high = True
    Next
    If state = 0 And wide And high Then state = &H1000000
    If XLib.XGetGeometry(Dpy, w.Handle, r, x, y, ww, hh, b, d) = 0 Then Exit Sub
    XLib.XTranslateCoordinates Dpy, w.Handle, RootWnd, 0, 0, x, y, r
    x = x - w.OutLeft - OriginX: y = y - w.OutTop - OriginY
    If state = &H20000000 Then
        If (w.Style And state) = 0 Then ToState w, state, 20
        Exit Sub
    End If
    w.AtX = x: w.AtY = y: w.AtW = ww: w.AtH = hh
    flags = 20                                                             ' SWP_NOACTIVATE, NOZORDER
    ww = ww + w.OutLeft + w.OutRight: hh = hh + w.OutTop + w.OutBottom
    If state = 0 And (w.Style And &H21000000) = 0 Then
        If x <> w.X Or y <> w.Y Or ww <> w.W Or hh <> w.H Then
            TellPull w, x, y, ww, hh
            If w.Handle = 0 Then Exit Sub
        End If
    End If
    If (w.Style And &H21000000) <> state Then
        If (w.Style And &H21000000) = 0 Then w.BackX = w.X: w.BackY = w.Y: w.BackW = w.W: w.BackH = w.H
        w.Style = (w.Style And Not &H21000000) Or state
        SetPos w, 0, x, y, ww, hh, flags Or 32, True
    ElseIf x <> w.X Or y <> w.Y Or ww <> w.W Or hh <> w.H Then
        SetPos w, 0, x, y, ww, hh, flags
    End If
End Sub

' The window manager gave w another place. While a mouse button is down (and none of the program's windows has the mouse) it is the user who pulls it:
' WM_ENTERSIZEMOVE at the start, WM_EXITSIZEMOVE when the button is up, WM_MOVING or WM_SIZING for each place. The window manager does not ask before,
' so what the program makes of the rectangle comes true at the end.
Private Sub TellPull(ByVal w As WinData, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long)
    Dim r(0 To 3) As Long, side As Long
    If Not w.IsPulled Then
        If CaptureWnd <> 0 Then Exit Sub
        If Not ButtonHeld() Then Exit Sub
        w.IsPulled = True
        w.HasWish = False
        StartClock w.Handle, PULL_CLOCK, 50, AddressOf PullTurn
        SendTo w, 561, 0, 0
        If w.Handle = 0 Then Exit Sub
    End If
    r(0) = X: r(1) = Y: r(2) = X + Wide: r(3) = Y + High
    If Wide <> w.W Then side = IIf(X <> w.X, 1, 2)
    If High <> w.H Then side = side + IIf(Y <> w.Y, 3, 6)
    SendTo w, IIf(side = 0, 534, 532), IIf(side = 0, 9, side), VarPtr(r(0))
    w.HasWish = r(0) <> X Or r(1) <> Y Or r(2) <> X + Wide Or r(3) <> Y + High
    w.WishX = r(0): w.WishY = r(1): w.WishW = r(2) - r(0): w.WishH = r(3) - r(1)
End Sub

Private Function ButtonHeld() As Boolean
    Dim r As LongLong, c As LongLong, x As Long, y As Long, wx As Long, wy As Long, s As Long
    XLib.XQueryPointer Dpy, RootWnd, r, c, x, y, wx, wy, s
    ButtonHeld = (s And &H700) <> 0
End Function

Private Sub PullTurn(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal When As Long)
    Dim w As WinData
    Set w = WinOf(hWnd)
    If ButtonHeld() Or w.ToCheck Then w.PullTurns = 0: Exit Sub
    w.PullTurns = w.PullTurns + 1
    If w.HasWish And w.PullTurns < 4 Then Exit Sub                         ' (the window manager's last word may still come)
    w.PullTurns = 0
    StopClock hWnd, PULL_CLOCK
    w.IsPulled = False
    If w.HasWish Then w.HasWish = False: SetPos w, 0, w.WishX, w.WishY, w.WishW, w.WishH, 20
    If w.Handle <> 0 Then SendTo w, 562, 0, 0
End Sub

' ---------------------------------------------------------------- the mouse

Private Sub MouseInput(ByVal P As LongLong, ByVal w As WinData, ByVal Msg As Long, ByVal Param As LongLong)
    Dim e As Entry
    If w.Host <> 0 Then If Not w.Shape Is Nothing Or mAway Then If IsAway(P, w, Msg, Param) Then Exit Sub
    e.hWnd = w.Handle: e.Msg = Msg: e.State = MemLong(P + 80)
    If Msg = 675 Then e.State = 0
    e.W = Param
    e.When = Clock()
    e.Stamp = MemLongLong(P + 56)
    If e.Stamp = 0 Then e.Stamp = e.When                                   ' (made by a program that gives no time)
    e.X = MemLong(P + 72) - OriginX: e.Y = MemLong(P + 76) - OriginY
    e.Raw = True
    If TouchProc <> 0 And Msg <> 675 Then e.Stroke = CallProc(TouchProc, 0, 2, MemLongLong(P + 56), 0)
    If mInEnd > mInFirst And Msg = 512 Then
        If mInput(mInEnd - 1).Msg = 512 And mInput(mInEnd - 1).Raw And mInput(mInEnd - 1).State = e.State And mInput(mInEnd - 1).Stroke = e.Stroke Then mInput(mInEnd - 1) = e: Exit Sub
    End If
    Append mInput, mInFirst, mInEnd, e
End Sub

' How long RestingMouse waits yet, for what else changes: 10 ms in all.
Private Function RestingIn(ByVal Now_ As LongLong) As LongLong
    If mCheckAt = 0 Then mCheckAt = Now_ + 10
    If mCheckAt > Now_ Then RestingIn = mCheckAt - Now_
End Function

' Windows changed (which ones does not matter), and the mouse rests: as in Windows, one WM_MOUSEMOVE, with its WM_SETCURSOR, tells the window that is
' below it now, or the one that has the capture. When the mouse itself moved, that tells it. (tests/step9/resting)
Private Sub RestingMouse()
    Dim r As LongLong, c As LongLong, x As Long, y As Long, wx As Long, wy As Long, e As Entry, t As WinData
    MouseCheck = False: mCheckAt = 0
    If Not mMouseIn And CaptureWnd = 0 Or mAway Or mInEnd > mInFirst Then Exit Sub
    XLib.XQueryPointer Dpy, RootWnd, r, c, x, y, wx, wy, e.State
    e.X = x - OriginX: e.Y = y - OriginY
    If CaptureWnd <> 0 Then Set t = WinOf(CaptureWnd) Else Set t = WindowAt(e.X, e.Y, Nothing)
    If t Is Nothing Then Exit Sub
    e.hWnd = TopOf(t).Handle: e.Msg = 512: e.Raw = True
    e.When = Clock(): e.Stamp = e.When
    Append mInput, mInFirst, mInEnd, e
End Sub

' The guest w has a shape (SetWindowRgn), and the mouse is where it has nothing, or does not want it: what it is in gets that. (For the X server a
' guest is always a rectangle.)
Private Function IsAway(ByVal P As LongLong, ByVal w As WinData, ByVal Msg As Long, ByVal Param As LongLong) As Boolean
    Dim k As WinData, x As Long, y As Long, e As Entry
    If Msg = 675 Then
        IsAway = mAway
    ElseIf mAwayHeld > 0 Then
        IsAway = True
    ElseIf CaptureWnd = 0 And Not w.Shape Is Nothing Then
        x = MemLong(P + 72) - OriginX: y = MemLong(P + 76) - OriginY
        Set k = WindowAt(x, y, w)
        If k Is Nothing Then
            IsAway = True
        ElseIf k Is w Then
            IsAway = (SendTo(w, 132, 0, TwoWords(x, y)) = -1)
        End If
    End If
    If IsAway Then
        If Not mAway And mMouseIn Then
            mMouseIn = False
            e.hWnd = w.Handle: e.Msg = 675: e.Raw = True
            Append mInput, mInFirst, mInEnd, e
        End If
        mMouseIn = False
        mAway = (Msg <> 675)
        If Msg = 513 Or Msg = 516 Or Msg = 519 Or Msg = 523 Then mAwayHeld = mAwayHeld + 1
        If (Msg = 514 Or Msg = 517 Or Msg = 520 Or Msg = 524) And mAwayHeld > 0 Then mAwayHeld = mAwayHeld - 1
        AskOwner AskMouse, w.Host, P, Msg, Param
    ElseIf mAway Then
        mAway = False
        AskOwner AskMouse, w.Host, P, 675
    End If
End Function

' That for the top window w here.
Public Sub MouseThrough(ByVal w As WinData, ByVal P As LongLong, ByVal Msg As Long, ByVal Param As LongLong)
    mMouseIn = (Msg <> 675)
    MouseInput P, w, Msg, Param
End Sub

' The mouse left the top window w for one of another module in it. (For its own children it stays in it.)
Private Function IntoGuest(ByVal w As WinData, ByVal P As LongLong) As Boolean
    Dim k As WinData
    Set k = WindowAt(MemLong(P + 72) - OriginX, MemLong(P + 76) - OriginY, w)
    If Not k Is Nothing Then IntoGuest = k.HasGuest
End Function

Private Sub ButtonEvent(ByVal P As LongLong, ByVal w As WinData)
    Dim down As Boolean
    down = (MemLong(P) = 4)
    Select Case MemLong(P + 84)
    Case 1: MouseInput P, w, IIf(down, 513, 514), 0
    Case 2: MouseInput P, w, IIf(down, 519, 520), 0
    Case 3: MouseInput P, w, IIf(down, 516, 517), 0
    Case 4: If down Then MouseInput P, w, 522, 120
    Case 5: If down Then MouseInput P, w, 522, -120
    Case 6: If down Then MouseInput P, w, 526, -120
    Case 7: If down Then MouseInput P, w, 526, 120
    Case 8, 9: MouseInput P, w, IIf(down, 523, 524), MemLong(P + 84) - 7
    End Select
End Sub

' The keys that are held with a message of the mouse: MK_...
Private Function HeldNow() As Long
    If mKeys(1) > 127 Then HeldNow = 1
    If mKeys(2) > 127 Then HeldNow = HeldNow Or 2
    If mKeys(16) > 127 Then HeldNow = HeldNow Or 4
    If mKeys(17) > 127 Then HeldNow = HeldNow Or 8
    If mKeys(4) > 127 Then HeldNow = HeldNow Or 16
    If mKeys(5) > 127 Then HeldNow = HeldNow Or 32
    If mKeys(6) > 127 Then HeldNow = HeldNow Or 64
End Function

' The window that a message of the mouse is for, and its place there. False: for none.
Private Function FindTarget(E As Entry, ByVal Removes As Boolean) As Boolean
    Dim w As WinData, hit As Long, x As Long, y As Long, t As WinData
    If E.Msg = 675 Then
        If CaptureWnd = 0 And Not mMouseIn Then MouseLeft
        Exit Function
    End If
    If E.Stroke <> 0 Then If CallProc(TouchProc, 0, 3, E.Stroke, 0) <> 0 Then Exit Function       ' (the program deals with the pen)
    Set t = WinOf(E.hWnd)
    If CaptureWnd <> 0 And E.Msg <> 522 And E.Msg <> 526 Then
        Set w = WinOf(CaptureWnd)
        hit = 1
    Else
        If t Is Nothing Then Exit Function
        If t.Host <> 0 Then
            If Not HostPlace(t, x, y) Then
                If Removes And (E.Msg = 513 Or E.Msg = 516 Or E.Msg = 519) Then AskOwner AskActivate, t.Host
                Exit Function
            End If
        End If
        Set w = WindowAt(E.X, E.Y, t)
        If w Is Nothing Then Exit Function
        E.hWnd = w.Handle
        If (w.Style And &H8000000) <> 0 Then
            ' only a top window is found when it is disabled
            If Removes And (E.Msg = 513 Or E.Msg = 516 Or E.Msg = 519) Then
                SendTo w, 32, w.Handle, TwoWords(-2, E.Msg)
                Set w = EnabledTop()
                If Not w Is Nothing Then XActivate w
            End If
            Exit Function
        End If
        hit = SendTo(w, 132, 0, TwoWords(E.X, E.Y))                        ' WM_NCHITTEST
        If w.Handle = 0 Then Exit Function
    End If
    E.hWnd = w.Handle
    E.State = hit                                                          ' (its keys are not needed any more)
    ClientPlace w, x, y
    If E.Msg = 522 Or E.Msg = 526 Then
        E.L = TwoWords(E.X, E.Y)
    ElseIf hit = 1 Then
        E.L = TwoWords(E.X - x, E.Y - y)
    Else
        E.Msg = E.Msg - 352                                                ' WM_NCMOUSEMOVE and the others
        E.L = TwoWords(E.X, E.Y)
    End If
    FindTarget = True
End Function

Private Sub MouseLeft()
    Dim h As LongLong
    h = mLeave
    mLeave = 0: mOver = 0
    HoverEnd
    If h <> 0 Then Post h, 675, 0, 0
End Sub

' A message of the mouse is taken: the buttons, a double click, the pointer, activation. False: it is not given to the program.
Private Function MouseSeen(E As Entry, ByVal Removes As Boolean) As Boolean
    Dim raw As Long, w As WinData, t As WinData, k As Long, r As LongLong, isDown As Boolean
    MouseSeen = True
    Set w = WinOf(E.hWnd)
    raw = E.Msg
    If raw < 256 Then raw = raw + 352
    Select Case raw
    Case 513, 514: k = 1
    Case 516, 517: k = 2
    Case 519, 520: k = 4
    Case 523, 524: k = 4 + E.W
    End Select
    isDown = raw = 513 Or raw = 516 Or raw = 519 Or raw = 523
    If Removes Then
        If k <> 0 Then
            If isDown Then mKeys(k) = (mKeys(k) Xor 1) Or 128 Else mKeys(k) = mKeys(k) And 1
        End If
        If mOver <> E.hWnd Then
            If mLeave <> 0 And mLeave <> E.hWnd Then Post mLeave, 675, 0, 0: mLeave = 0
            mOver = E.hWnd
        End If
    End If
    If isDown Then
        If mClickWnd = E.hWnd And mClickMsg = raw And Abs(E.Stamp - mClickTime) <= 500 And Abs(E.X - mClickX) <= 2 And Abs(E.Y - mClickY) <= 2 Then
            If (w.Kind.Style And 8) <> 0 Or E.Msg < 256 Then E.Msg = E.Msg + 2
            If Removes Then mClickWnd = 0
        ElseIf Removes Then
            mClickWnd = E.hWnd: mClickMsg = raw: mClickTime = E.Stamp: mClickX = E.X: mClickY = E.Y
        End If
    End If
    If raw = 522 Or raw = 526 Or raw = 523 Or raw = 524 Then
        E.W = HeldNow() Or (E.W And 65535) * 65536
    ElseIf E.Msg < 256 Then
        E.W = E.State
    Else
        E.W = HeldNow()
    End If
    If Not Removes Then Exit Function
    If isDown And CaptureWnd = 0 Then
        Set t = TopOf(w)
        If t.Host <> 0 Then
            r = SendTo(w, 33, t.Handle, TwoWords(E.State, raw))
            If r <> 3 And r <> 4 And t.Host <> 0 Then AskOwner AskActivate, t.Host
            If r = 2 Or r = 4 Then MouseSeen = False: Exit Function
        ElseIf ActiveTop <> t.Handle Then
            r = SendTo(w, 33, t.Handle, TwoWords(E.State, raw))            ' WM_MOUSEACTIVATE
            If r <> 3 And r <> 4 And t.Managed And t.Handle <> 0 Then Activate t, True
            If r = 2 Or r = 4 Then MouseSeen = False: Exit Function
        End If
    End If
    If CaptureWnd = 0 And w.Handle <> 0 And raw < 522 Then SendTo w, 32, E.hWnd, TwoWords(E.State, raw)      ' WM_SETCURSOR
End Function

Public Sub WantLeave(ByVal P As LongLong)
    Dim f As Long, h As LongLong
    f = MemLong(P + 4): h = MemLongLong(P + 8)
    If (f And 1) <> 0 Then                                                 ' TME_HOVER
        If f < 0 Then
            If mHover = h Then HoverEnd
        ElseIf mOver = h Or CaptureWnd = h Then
            HoverEnd
            mHover = h
            mHoverTime = MemLong(P + 16)
            If mHoverTime <= 0 Then mHoverTime = 400                       ' HOVER_DEFAULT
            HoverStart
        End If
    End If
    If (f And 2) = 0 Then Exit Sub
    If f < 0 Then
        If mLeave = h Then mLeave = 0
    ElseIf mOver = h Or CaptureWnd = h Then
        mLeave = h
    Else
        Post h, 675, 0, 0
    End If
End Sub

Private Sub HoverStart()
    mHoverX = mSpot(0): mHoverY = mSpot(1)
    StartClock mHover, HOVER_CLOCK, mHoverTime, AddressOf HoverTurn
End Sub

Private Sub HoverEnd()
    If mHover <> 0 Then StopClock mHover, HOVER_CLOCK
    mHover = 0
End Sub

' The mouse has rested: WM_MOUSEHOVER, once.
Private Sub HoverTurn(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal When As Long)
    Dim x As Long, y As Long
    HoverEnd
    If WinOf(hWnd) Is Nothing Then Exit Sub
    ClientPlace WinOf(hWnd), x, y
    Post hWnd, 673, HeldNow(), TwoWords(mSpot(0) - x, mSpot(1) - y)
End Sub

' SetCursor. Gives the one before.
Public Function Pointer(ByVal Handle As LongLong) As LongLong
    Dim w As WinData
    Pointer = PointerNow
    PointerNow = Handle
    If CaptureWnd <> 0 Then
        ' (the pointer of the top window that has the grab is the one that is seen)
        Set w = Root.FirstKid
        Do Until w Is Nothing
            If w.AtMapped Then ShowPointerOn w, Handle
            Set w = w.NextKid
        Loop
    ElseIf mOver <> 0 Then
        ShowPointerOn TopOf(WinOf(mOver)), Handle
    End If
End Function

' ---------------------------------------------------------------- the keyboard

Private Sub KeyEvent(ByVal P As LongLong, ByVal w As WinData)
    Dim e As Entry, code As Long, vk As Long, sym As LongLong, status As Long, buf(0 To 255) As Byte, n As Long, s As String, scan As Long, isDown As Boolean
    Dim alt As Boolean, i As Long, more() As Byte
    isDown = (MemLong(P) = 2)
    LastTime = MemLongLong(P + 56)
    code = MemLong(P + 84)
    e.State = MemLong(P + 80)
    e.When = Clock()
    If ProjectHomes Then e.Stamp = TopOf(w).Handle
    e.X = MemLong(P + 72) - OriginX: e.Y = MemLong(P + 76) - OriginY
    If isDown Then
        If w.Input <> 0 Then
            n = XLib.Xutf8LookupString(w.Input, P, VarPtr(buf(0)), 255, sym, status)
            If status = -1 Then                                            ' XBufferOverflow
                ReDim more(0 To n)
                n = XLib.Xutf8LookupString(w.Input, P, VarPtr(more(0)), n, sym, status)
                s = Utf16Of(VarPtr(more(0)))
            Else
                If status <> 2 And status <> 4 Then n = 0
                buf(n) = 0
                s = Utf16Of(VarPtr(buf(0)))
            End If
        Else
            n = XLib.XLookupString(P, VarPtr(buf(0)), 255, sym, 0)
            For i = 0 To n - 1: s = s & ChrW$(buf(i)): Next
        End If
        If code = 0 Then
            ' a text from an input method
            If Committed(s) Then Exit Sub
            For i = 1 To Len(s)
                If FocusWnd <> 0 Then Post FocusWnd, 258, AscW(Mid$(s, i, 1)) And 65535, 1
            Next
            Exit Sub
        End If
    End If
    vk = KeyOf(code, (e.State \ 8192) And 3, (e.State And 16) <> 0)
    If vk = 0 Then
        If isDown Then i = CommandOf(XLib.XkbKeycodeToKeysym(Dpy, code, 0, 0)) Else i = 0
        If i <> 0 And FocusWnd <> 0 Then Post FocusWnd, 793, FocusWnd, i * 65536: Exit Sub          ' WM_APPCOMMAND
        If s = "" Then Exit Sub
        vk = 255
    End If
    If isDown And vk >= 166 And vk <= 183 And FocusWnd <> 0 Then Post FocusWnd, 793, FocusWnd, (vk - 165) * 65536       ' (a browser, volume or media key)
    AddKey e, vk, code, isDown, s
End Sub

' The extra keys that Windows has no code for, only a command.
Private Function CommandOf(ByVal Sym As Long) As Long
    Select Case Sym
    Case &HFF6A&: CommandOf = 27                                           ' Help, Find, Undo, Redo
    Case &HFF68&: CommandOf = 28
    Case &HFF65&: CommandOf = 34
    Case &HFF66&: CommandOf = 35
    Case &H1008FF68&: CommandOf = 29                                       ' XF86New, Open, Close, Save
    Case &H1008FF6B&: CommandOf = 30
    Case &H1008FF56&: CommandOf = 31
    Case &H1008FF77&: CommandOf = 32
    Case &H1008FF57&: CommandOf = 36                                       ' Copy, Cut, Paste
    Case &H1008FF58&: CommandOf = 37
    Case &H1008FF6D&: CommandOf = 38
    Case &H1008FF72&: CommandOf = 39                                       ' Reply, MailForward, Send, Spell
    Case &H1008FF90&: CommandOf = 40
    Case &H1008FF7B&: CommandOf = 41
    Case &H1008FF7C&: CommandOf = 42
    Case &H1008FFB2&: CommandOf = 24                                       ' AudioMicMute, AudioRecord, AudioForward, AudioRewind
    Case &H1008FF1C&: CommandOf = 48
    Case &H1008FF97&: CommandOf = 49
    Case &H1008FF3E&: CommandOf = 50
    End Select
End Function

' A key that begins a letter with an accent: the input method keeps it, but the program hears of the key.
Private Sub DeadKey(ByVal P As LongLong)
    Dim sym As LongLong, e As Entry, code As Long, vk As Long
    code = MemLong(P + 84)
    If code = 0 Then Exit Sub
    XLib.XLookupString P, 0, 0, sym, 0
    If (sym < &HFE50& Or sym > &HFE93&) And sym <> &HFF20& Then Exit Sub    ' dead_grave ..., Multi_key
    e.State = MemLong(P + 80): e.When = Clock()
    vk = KeyOf(code, (e.State \ 8192) And 3, False)
    If vk <> 0 Then AddKey e, vk, code, True, ""
End Sub

' W: the key; State: X's; L: scan code, extended key and whether it goes up. The rest is known when it is taken.
Private Sub AddKey(E As Entry, ByVal Vk As Long, ByVal Code As Long, ByVal IsDown As Boolean, ByVal Text As String)
    Dim scan As Long, ext As Boolean, c As Entry
    scan = ScanOf(Code, ext)
    E.L = 1 + scan * 65536
    If ext Then E.L = E.L + &H1000000
    If Not IsDown Then E.L = E.L Or &H80000000^
    If Vk = 230 Then                                                       ' AltGr is Ctrl and Alt
        E.State = E.State Or 128                                           ' (else KeySeen takes the Ctrl for one that was let go)
        c = E
        c.W = 17: c.Msg = IIf(IsDown, 256, 257): c.L = 1 + 29 * 65536 + IIf(IsDown, 0, &H80000000^)
        Append mInput, mInFirst, mInEnd, c
        Vk = 18
        E.L = E.L Or &H1000000
    End If
    E.W = Vk
    E.Msg = IIf(IsDown, 256, 257)
    If Text <> "" Then
        mTextTurn = mTextTurn Mod 255 + 1
        mTexts(mTextTurn) = Text
        E.Text = mTextTurn
    End If
    Append mInput, mInFirst, mInEnd, E
End Sub

' A key is taken: what is held changes, and the message gets its last parts.
Private Sub KeySeen(E As Entry)
    Dim vk As Long, alt As Boolean, ctrl As Boolean, isDown As Boolean
    vk = E.W
    isDown = E.Msg = 256
    ' (what was pressed or let go while another program had the keys)
    If isDown Then
        If (E.State And 1) = 0 Then mKeys(16) = mKeys(16) And 1
        If (E.State And 4) = 0 And (E.State And 128) = 0 Then mKeys(17) = mKeys(17) And 1
        If (E.State And 8) = 0 And (E.State And 128) = 0 Then mKeys(18) = mKeys(18) And 1
    End If
    If isDown And vk = 112 Then Post IIf(FocusWnd <> 0, FocusWnd, ActiveTop), 77, 0, 0      ' WM_KEYF1
    If isDown And vk <> 18 And vk <> 121 And BarProc <> 0 Then CallProc BarProc, 0, BAR_KEYOFF, 0, 0
    If vk <> 20 Then mKeys(20) = (mKeys(20) And 128) Or -((E.State And 2) <> 0)
    If vk <> 144 Then mKeys(144) = (mKeys(144) And 128) Or -((E.State And 16) <> 0)
    alt = mKeys(18) > 127: ctrl = mKeys(17) > 127
    If mKeys(vk) > 127 Then E.L = E.L Or &H40000000                         ' it was down before
    If isDown Then
        If mKeys(vk) < 128 Then mKeys(vk) = (mKeys(vk) Xor 1) Or 128
    Else
        mKeys(vk) = mKeys(vk) And 1
    End If
    If (alt And Not ctrl) Or (vk = 18 And Not ctrl) Or vk = 121 Then
        E.Msg = E.Msg + 4                                                  ' WM_SYSKEYDOWN, WM_SYSKEYUP
        If alt Or (vk = 18 And isDown) Then E.L = E.L Or &H20000000
        If vk = 18 And Not isDown Then E.L = E.L And Not &H20000000^
        If vk = 121 And Not alt Then E.L = E.L And Not &H20000000^
    End If
    If NextPartner(0) <> 0 Then TellOthers TellKeys, VarPtr(mKeys(0)), E.Text, StrPtr(mTexts(E.Text))
    If FocusWnd = 0 And E.Msg = 256 Then E.Msg = 260                        ' (nobody has the focus: it is for the window itself)
End Sub

Public Function KeyState(ByVal Vk As Long) As Integer
    Select Case Vk
    Case 160, 161: Vk = 16
    Case 162, 163: Vk = 17
    Case 164, 165: Vk = 18
    End Select
    If Vk < 0 Or Vk > 255 Then Exit Function
    KeyState = mKeys(Vk) And 1
    If mKeys(Vk) > 127 Then KeyState = KeyState Or &H8000
End Function

' TranslateMessage: the characters of a key that went down.
Public Function Characters(ByVal P As LongLong) As Boolean
    Dim s As String, i As Long, msg As Long, vk As Long, ctrl As Boolean, c As Long, h As LongLong
    msg = MemLong(P + 8)
    If msg <> 256 And msg <> 260 Then Exit Function
    Characters = True
    h = MemLongLong(P)
    vk = MemLongLong(P + 16)
    ctrl = mKeys(17) > 127
    If ctrl And mKeys(18) < 128 Then
        ' with Ctrl: the control characters that Windows gives
        Select Case vk
        Case 65 To 90: c = vk - 64
        Case 8: c = 127
        Case 13: c = 10
        Case 27, 219: c = 27
        Case 220, 226: c = 28
        Case 221: c = 29
        Case 32: c = 32
        Case 3: c = 3
        End Select
        If mKeys(16) > 127 And vk = 54 Then c = 30
        If mKeys(16) > 127 And vk = 189 Then c = 31
        If c <> 0 Then PostAhead h, msg + 2, c, MemLongLong(P + 24)
        Exit Function
    End If
    Select Case vk
    Case 8, 9, 13, 27: s = ChrW$(vk)
    Case 46: s = ""
    Case Else
        i = MemLong(P + 44)
        If i > 0 And i < 256 Then s = mTexts(i)
    End Select
    If Len(s) = 1 Then If AscW(s) < 32 And vk > 27 Then Exit Function
    For i = 1 To Len(s)
        PostAhead h, msg + 2, AscW(Mid$(s, i, 1)) And 65535, MemLongLong(P + 24)
    Next
End Function

Private Sub PostAhead(ByVal hWnd As LongLong, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    Post hWnd, Msg, W, L
End Sub

Private Function KeyOf(ByVal Code As Long, ByVal Group As Long, ByVal Num As Boolean) As Long
    KeyOf = KeyOfSym(XLib.XkbKeycodeToKeysym(Dpy, Code, Group, 0), Code, Num)
End Function

' Windows' code of a key. Codes of X are those of the PC's keyboard and 8; letters go by what is written on them.
Public Function KeyOfSym(ByVal Sym As Long, ByVal Code As Long, ByVal Num As Boolean) As Long
    Select Case Sym
    Case 97 To 122: KeyOfSym = Sym - 32: Exit Function
    Case 65 To 90: KeyOfSym = Sym: Exit Function
    Case 43: KeyOfSym = 187: Exit Function                                    ' + , - .
    Case 44: KeyOfSym = 188: Exit Function
    Case 45: KeyOfSym = 189: Exit Function
    Case 46: KeyOfSym = 190: Exit Function
    Case &HFE03&: KeyOfSym = 230: Exit Function                               ' ISO_Level3_Shift
    Case &HFE20&: KeyOfSym = 9: Exit Function                                 ' ISO_Left_Tab
    Case &HFFE3&, &HFFE4&: KeyOfSym = 17: Exit Function
    Case &HFFE5&: KeyOfSym = 20: Exit Function
    Case &HFFE1&, &HFFE2&: KeyOfSym = 16: Exit Function
    Case &HFFE7& To &HFFEA&: KeyOfSym = 18: Exit Function
    Case &HFFEB&: KeyOfSym = 91: Exit Function
    Case &HFFEC&: KeyOfSym = 92: Exit Function
    Case &HFF1B&: KeyOfSym = 27: Exit Function
    Case &HFF08&: KeyOfSym = 8: Exit Function
    Case &HFF09&: KeyOfSym = 9: Exit Function
    Case &HFF0D&, &HFF8D&: KeyOfSym = 13: Exit Function
    Case &HFFBE& To &HFFD5&: KeyOfSym = Sym - &HFFBE& + 112: Exit Function      ' F1 to F24
    Case &HFF50& To &HFF58&
        KeyOfSym = Choose(sym - &HFF4F&, 36, 37, 38, 39, 40, 33, 34, 35, 36): Exit Function
    Case &HFF63&: KeyOfSym = 45: Exit Function
    Case &HFFFF&: KeyOfSym = 46: Exit Function
    Case &HFF67&: KeyOfSym = 93: Exit Function
    Case &HFF61&: KeyOfSym = 44: Exit Function
    Case &HFF13&: KeyOfSym = 19: Exit Function
    Case &HFF6B&: KeyOfSym = 3: Exit Function                                  ' Break
    Case &HFF14&: KeyOfSym = 145: Exit Function
    Case &HFF7F&: KeyOfSym = 144: Exit Function
    Case &HFFAF&: KeyOfSym = 111: Exit Function
    Case &HFFAA&: KeyOfSym = 106: Exit Function
    Case &HFFAD&: KeyOfSym = 109: Exit Function
    Case &HFFAB&: KeyOfSym = 107: Exit Function
    Case &H1008FF11&: KeyOfSym = 174: Exit Function                          ' the extra keys: volume, media, browser, programs (XF86...)
    Case &H1008FF12&: KeyOfSym = 173: Exit Function
    Case &H1008FF13&: KeyOfSym = 175: Exit Function
    Case &H1008FF14&, &H1008FF31&: KeyOfSym = 179: Exit Function
    Case &H1008FF15&: KeyOfSym = 178: Exit Function
    Case &H1008FF16&: KeyOfSym = 177: Exit Function
    Case &H1008FF17&: KeyOfSym = 176: Exit Function
    Case &H1008FF18&: KeyOfSym = 172: Exit Function
    Case &H1008FF19&: KeyOfSym = 180: Exit Function
    Case &H1008FF1B&: KeyOfSym = 170: Exit Function
    Case &H1008FF1D&: KeyOfSym = 183: Exit Function
    Case &H1008FF26&: KeyOfSym = 166: Exit Function
    Case &H1008FF27&: KeyOfSym = 167: Exit Function
    Case &H1008FF28&: KeyOfSym = 169: Exit Function
    Case &H1008FF29&, &H1008FF73&: KeyOfSym = 168: Exit Function
    Case &H1008FF30&: KeyOfSym = 171: Exit Function
    Case &H1008FF32&: KeyOfSym = 181: Exit Function
    Case &H1008FF33&: KeyOfSym = 182: Exit Function
    End Select
    Select Case Code
    Case 10 To 18: KeyOfSym = Code + 39
    Case 19: KeyOfSym = 48
    Case 20: KeyOfSym = 189
    Case 21: KeyOfSym = 187
    Case 24 To 33: KeyOfSym = Asc(Mid$("QWERTYUIOP", Code - 23, 1))
    Case 34: KeyOfSym = 219
    Case 35: KeyOfSym = 221
    Case 38 To 46: KeyOfSym = Asc(Mid$("ASDFGHJKL", Code - 37, 1))
    Case 47: KeyOfSym = 186
    Case 48: KeyOfSym = 222
    Case 49: KeyOfSym = 192
    Case 51: KeyOfSym = 220
    Case 52 To 58: KeyOfSym = Asc(Mid$("ZXCVBNM", Code - 51, 1))
    Case 59: KeyOfSym = 188
    Case 60: KeyOfSym = 190
    Case 61: KeyOfSym = 191
    Case 65: KeyOfSym = 32
    Case 94: KeyOfSym = 226
    Case 79 To 81, 83 To 85, 87 To 91                                      ' the keys with digits on the right
        If Num Then
            KeyOfSym = Choose(Code - 78, 103, 104, 105, 0, 100, 101, 102, 0, 97, 98, 99, 96, 110)
        Else
            KeyOfSym = Choose(Code - 78, 36, 38, 33, 0, 37, 12, 39, 0, 35, 40, 34, 45, 46)
        End If
    End Select
End Function

' The code of the key's place, as a PC's keyboard gives it.
Private Function ScanOf(ByVal Code As Long, ByRef Ext As Boolean) As Long
    If Code < 97 Then ScanOf = Code - 8: Exit Function
    Ext = True
    Select Case Code
    Case 104: ScanOf = 28
    Case 105: ScanOf = 29
    Case 106: ScanOf = 53
    Case 107: ScanOf = 55
    Case 108: ScanOf = 56
    Case 110 To 112: ScanOf = Code - 39                                    ' Home, up, page up
    Case 113: ScanOf = 75
    Case 114: ScanOf = 77
    Case 115 To 119: ScanOf = Code - 36                                    ' End, down, page down, Ins, Del
    Case 127: ScanOf = 69: Ext = False
    Case 133: ScanOf = 91
    Case 134: ScanOf = 92
    Case 135: ScanOf = 93
    Case Else: Ext = False
    End Select
End Function

' MapVirtualKey: 0 the place of a key, 1 the key of a place, 2 what is written on it.
Public Function MapKey(ByVal Code As Long, ByVal Kind As Long) As Long
    Dim c As Long, ext As Boolean, sym As Long
    If Kind = 1 Or Kind = 3 Then MapKey = KeyOf(Code + 8, 0, False): Exit Function
    If Kind = 2 And ((Code >= 48 And Code <= 57) Or (Code >= 65 And Code <= 90)) Then MapKey = Code: Exit Function
    For c = 9 To 135
        If KeyOf(c, 0, Code >= 96 And Code <= 110) = Code Then Exit For
    Next
    If c > 135 Then Exit Function
    If Kind <> 2 Then MapKey = ScanOf(c, ext): Exit Function
    sym = XLib.XkbKeycodeToKeysym(Dpy, c, 0, 0)
    If Code >= 96 And Code <= 111 Then MapKey = Asc(Mid$("0123456789*+,-./", Code - 95, 1)): Exit Function
    If sym < 256 Then MapKey = AscW(UCase$(ChrW$(sym)))
    If sym >= &H1000100 Then MapKey = AscW(UCase$(ChrW$(sym And 65535)))
    Select Case Code
    Case 8, 9, 13, 27: MapKey = Code
    End Select
End Function

' ---------------------------------------------------------------- painting

' The part of w that is not client area is drawn.
Public Sub PaintFrame(ByVal w As WinData)
    If Not w.DirtyFrame Then Exit Sub
    w.DirtyFrame = False
    If w.InLeft > w.OutLeft Or w.InTop > w.OutTop Or w.InRight > w.OutRight Or w.InBottom > w.OutBottom Then SendTo w, 133, 1, 0         ' WM_NCPAINT
End Sub

' UpdateWindow: everything in it that waits, now.
Public Sub PaintNow(ByVal w As WinData)
    Dim k As WinData, n As Long, last As WinData
    Do
        If w.Handle = 0 Then Exit Sub
        Set k = NextToPaint(w)
        If k Is Nothing Then Exit Sub
        PaintFrame k
        If k.Handle <> 0 Then If Not ToPaint(k) Is Nothing Then SendTo k, 15, 0, 0
        ' (a window that does not call BeginPaint would be asked for ever)
        If k Is last Then n = n + 1 Else n = 0
        If n > 2 Then If Not k.Dirty Is Nothing Then k.Dirty.Clear
        Set last = k
    Loop
End Sub
