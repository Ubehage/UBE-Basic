Attribute VB_Name = "Carry"
' Windows belong to the thread that made them. What another thread does with a form, a control or Screen is carried to that thread, the
' home of the windows, and the other one waits (compiler/DESIGN.md "Forms and threads"). The compiler writes the calls of CarryCall into
' the members that need it, and only into programs with a second thread (ProjectCarried).
'
' The home is known by one procedure, its door: Door(What, Milliseconds), called through its address. It can be that of any kind of
' windows (FormData.FormDoor is the one of std-lib's own forms).
Option Explicit

Public Const DOOR_OPEN As Long = 0        ' this thread is the home from now on
Public Const DOOR_COUNT As Long = 1       ' how many windows there are; 0: the thread may stop being the home
Public Const DOOR_RING As Long = 2        ' on any thread: the home is to call CarryServe soon, in whatever loop it is
Public Const DOOR_WAIT As Long = 3        ' waits until it rings, something is to be drawn (which it does) or Milliseconds are over (-1: no limit)
Public Const DOOR_NEXT As Long = 4        ' handles the next message of any kind; waits for it as long as that
Public Const DOOR_CLOSE As Long = 5       ' this thread is the home no longer

' What CrossProc is asked, and the kinds of arguments that may be objects of other programs (CodeGen.CarryAway writes them).
Public Const CROSS_SEND As Long = 0       ' the caller: they go to the other thread
Public Const CROSS_TAKE As Long = 1       ' that one takes them
Public Const CROSS_RETURN As Long = 2     ' and sends back what it gives
Public Const CROSS_HAVE As Long = 3       ' the caller has that
Public Const CROSS_WAIT As Long = 4       ' the home waits
Public Const CROSS_TELLS As Long = 5      ' the window At is ADO's for its events: 1
Public Const CROSS_NOW As Long = 7        ' what ADO has to tell this thread is told now; the Boolean at At is True meanwhile
Public Const CROSS_BACK As Long = 6       ' as CROSS_RETURN, but there is no result
Public Const CROSS_VALUE As Long = 0      ' (added together)
Public Const CROSS_VARIANT As Long = 1
Public Const CROSS_REF As Long = 2
Public Const CROSS_RESULT As Long = 4
Public Const CROSS_ARRAY As Long = 8
Public Const CROSS_RECORD As Long = 16
Public Const CROSS_TEXT As Long = 32      ' a String: only freed when the member cannot be called
Public BeforeCall As LongLong             ' what the home does before each call: Feeds.CatchUpAll, once an ADO Recordset is shown
Public CrossProc As LongLong              ' SysCross.CrossObjects, once a thread uses COM

' A call, on the stack of the thread that waits for it.
Private Const CR_NEXT As Long = 0         ' LongLong: the one that came before it
Private Const CR_PROC As Long = 8         ' LongLong: Proc(block, frame) calls the member. 0: the program's first thread wants to be the home
Private Const CR_FRAME As Long = 16       ' LongLong: the member's arguments
Private Const CR_DONE As Long = 24        ' Long: 1 when it is done
Private Const CR_STATUS As Long = 28      ' Long: what the member returned
Private Const CR_BLOCK As Long = 32       ' LongLong: the thread block of who waits
Private Const CR_ERR As Long = 40         ' the member's error (TB_ERRBYTES)
Private Const CR_THREAD As Long = 88      ' Long: the number of who waits, for the debugger
Private Const CR_SHAPE As Long = 96       ' LongLong: which arguments may be objects of other programs (CodeGen.CrossShape), 0 none
Private Const CR_CROSS As Long = 104      ' LongLong: and those that are on their way (SysCross)

Private Const CR_NUMBER As Long = 112     ' LongLong: where each thread has its own windows, the number of who waits, when that is to ring too

Private Const TB_ERRBYTES As Long = 48   ' the program's Err is there in the thread block (Runtime)

Private Const SHUT As LongLong = 0        ' in mCalls: no thread is the home
Private Const NONE As LongLong = 1        ' in mCalls: no call waits

Private mGate As LongLong                 ' held while the home changes
Private PerFormThread mCalls As LongLong                ' the newest call that the home has not seen yet; the others hang on it
Private PerFormThread mWaiting As LongLong              ' the calls that it has seen, the oldest first
Private PerFormThread mDoor As LongLong
Private mOwn As LongLong                  ' the thread block of the library's own thread, when that is the home
Private mThread As LongLong               ' that thread's handle
Private mStarted As Long                  ' 1: that thread has opened the door
Private mBusy As Long                     ' that thread: 1 while it has windows
Private PerFormThread mServing As Long                  ' how many calls the home is in the middle of
Public PerFormThread CarryTurn As LongLong              ' the home is in DoEvents, which serves until then (SysMilliseconds); 0: it is not
Private PerFormThread mInside As Long                   ' the home is in the middle of that many messages
Private mPast As Long                     ' 1: the program's first thread has had windows, and its Main still runs
Private mOffers As Long                   ' the threads that wait for the first one to be the home again
Private PerFormThread mRinging As Long                  ' the threads that are about to ring: the home stays until they have
Private mAsker As LongLong                ' the first thread's wish that waits for the end of the message
Private PerFormThread mLent() As Long                   ' the lock numbers of the threads that wait for the home's work now
Private PerFormThread mLentCount As Long
Private PerFormThread mLentRoom As Long
Private mAbroad(0 To 255) As Long         ' and of those that wait for an object of another program, which may be the home's

' Where each thread has its own windows (ProjectHomes; compiler/DESIGN.md "Forms and threads"), each that makes an object of a window's class is the home of its
' own ones. The object has the number of its thread (the compiler puts it there), which no later thread gets again. The variables above that are PerFormThread are
' a home's own; another thread finds them in that one's thread block, while it has mGate and the home is in the list.
Public PerFormThread HomeNumber As LongLong   ' this thread's, 0: none yet
Private PerFormThread mOpen As Long           ' 1: this thread has its hidden window
Private mHomeBlock() As LongLong
Private mHomeOf() As LongLong
Private mHomeCount As Long
Private mLastHome As LongLong
Public RingBlock As LongLong                  ' DOOR_RING: which thread's (under mGate)

' Which thread is the home when none is: here, and only here (owner's choice). The program's first thread when it is that which uses the first
' window, as in VB6; else a thread of the library's own, so the windows live while the program computes.
Private Function TakesHome() As Boolean
    TakesHome = (MemLong(ThreadBlock + TB_COM) And 2) <> 0
End Function

' ---------------------------------------------------------------- each thread has its own windows

' The number of this thread, for an object that it makes.
Public Function CarryOwner(ByVal Door As LongLong) As LongLong
    Dim was As LongLong, k As Long
    If HomeNumber = 0 Then
        mDoor = Door
        GuiBlock = ThreadBlock
        k = ComCall(Door, -1, DOOR_OPEN, 0)
        was = AtomicExchange(mCalls, NONE)
        SysLockEnter mGate
        If mHomeCount = 0 Then
            ReDim mHomeBlock(0 To 7): ReDim mHomeOf(0 To 7)
        ElseIf mHomeCount > UBound(mHomeBlock) Then
            ReDim Preserve mHomeBlock(0 To 2 * mHomeCount - 1): ReDim Preserve mHomeOf(0 To 2 * mHomeCount - 1)
        End If
        mLastHome = mLastHome + 1
        mHomeBlock(mHomeCount) = ThreadBlock
        mHomeOf(mHomeCount) = mLastHome
        mHomeCount = mHomeCount + 1
        HomeNumber = mLastHome
        SysLockLeave mGate
    End If
    CarryOwner = HomeNumber
End Function

' Its thread block, 0: the thread has ended. (Under mGate.)
Private Function BlockOf(ByVal Number As LongLong) As LongLong
    Dim i As Long
    For i = 0 To mHomeCount - 1
        If mHomeOf(i) = Number Then BlockOf = mHomeBlock(i): Exit Function
    Next
End Function

' CarryCall there: Owner is the number of the object's thread. When that has ended, or has no window and Door 0 says that none is needed, this thread does it itself;
' a form or a control of a thread that has ended is gone: error 364.
Public Function CarryHome(ByVal Proc As LongLong, ByVal Frame As LongLong, ByVal Door As LongLong, ByVal Shape As LongLong, ByVal Owner As LongLong) As Long
    Dim r(0 To 14) As LongLong, p As LongLong, b As LongLong, last As LongLong, k As Long
    CarryHome = -1
    If Owner = 0 Then Exit Function
    p = VarPtr(r(0))
    If Not HomeTakes(Owner, Door) Then
        If Door <> 0 Then CarryHome = 1: ErrSet 364, "", "Object was unloaded"
        Exit Function
    End If
    If CrossProc <> 0 Then If Shape <> 0 Then r(12) = Shape: If ComCall(CrossProc, -1, CROSS_SEND, Shape, Frame, p + CR_CROSS) <> 0 Then CarryHome = 1: ErrSet 430, "", "": Exit Function
    MemLongLong(p + CR_PROC) = Proc
    MemLongLong(p + CR_FRAME) = Frame
    MemLongLong(p + CR_BLOCK) = ThreadBlock
    MemLongLong(p + CR_NUMBER) = HomeNumber
#If DebugBuild Then
    MemLong(p + CR_THREAD) = SysThreadId()
#End If
    SysLockEnter mGate
    b = BlockOf(Owner)
    If b <> 0 Then
        b = b - ThreadBlock
        Do
            last = AtomicAdd(MemLongLong(VarPtr(mCalls) + b), 0)
            MemLongLong(p + CR_NEXT) = last
        Loop Until AtomicCompareExchange(MemLongLong(VarPtr(mCalls) + b), p, last) = last
        If last = NONE Then RingOne b + ThreadBlock
    End If
    SysLockLeave mGate
    If b = 0 Then
        ' (it ended just now: what was sent comes back)
        If r(12) <> 0 Then
            k = ComCall(CrossProc, -1, CROSS_TAKE, Shape, Frame, p + CR_CROSS)
            k = ComCall(CrossProc, -1, CROSS_HAVE, Shape, Frame, p + CR_CROSS)
        End If
        If Door <> 0 Then CarryHome = 1: ErrSet 364, "", "Object was unloaded"
        Exit Function
    End If
    ' (that one may need this one meanwhile)
    If HomeNumber <> 0 Then CarryWait p + CR_DONE, 0, -1 Else SysWaitWhile p + CR_DONE, 0, -1
    CarryHome = MemLong(p + CR_STATUS)
    k = 0
    If r(12) <> 0 Then k = ComCall(CrossProc, -1, CROSS_HAVE, Shape, Frame, p + CR_CROSS)
    If CarryHome = 1 Then
        ErrClear
        MemCopy ThreadBlock, p + CR_ERR, TB_ERRBYTES
    ElseIf CarryHome = 0 And k <> 0 Then
        CarryHome = 1
        ErrSet 430, "", ""
    End If
End Function

Private Function HomeTakes(ByVal Owner As LongLong, ByVal Door As LongLong) As Boolean
    Dim b As LongLong
    SysLockEnter mGate
    b = BlockOf(Owner)
    If b <> 0 Then HomeTakes = (Door <> 0 Or MemLong(VarPtr(mOpen) + b - ThreadBlock) <> 0)
    SysLockLeave mGate
End Function

' (Under mGate.)
Private Sub RingOne(ByVal Block As LongLong)
    Dim k As Long
    RingBlock = Block
    k = ComCall(MemLongLong(VarPtr(mDoor) + Block - ThreadBlock), -1, DOOR_RING, 0)
End Sub

' This thread ends, its forms are closed: nobody can ask it any more; what came until then is done.
Public Sub CarryLeave()
    Dim i As Long, was As LongLong
    If HomeNumber = 0 Then Exit Sub
    SysLockEnter mGate
    For i = 0 To mHomeCount - 1
        If mHomeOf(i) = HomeNumber Then
            mHomeCount = mHomeCount - 1
            mHomeOf(i) = mHomeOf(mHomeCount)
            mHomeBlock(i) = mHomeBlock(mHomeCount)
            Exit For
        End If
    Next
    SysLockLeave mGate
    Do While AtomicAdd(mCalls, 0) <> NONE Or mWaiting <> 0
        CarryServe
    Loop
End Sub

' ---------------------------------------------------------------- one thread has all windows

' Called at the start of a member when this thread is not the home: does it there. -1: this thread is to do it itself. Door 0: when there is no
' home, none is needed (nothing of the windows' thread can hang on it). Shape: which arguments may be objects of other programs.
Public Function CarryCall(ByVal Proc As LongLong, ByVal Frame As LongLong, ByVal Door As LongLong, ByVal Shape As LongLong) As Long
    Dim r(0 To 13) As LongLong, p As LongLong, last As LongLong, k As Long, offered As Boolean, once As Boolean
    CarryCall = -1
    p = VarPtr(r(0))
    Do
        last = AtomicAdd(mCalls, 0)
        If last = SHUT Then
            If Door = 0 Then Exit Do
            If mPast <> 0 Then If Not offered Then If Not TakesHome() Then offered = Offer()
            FindHome Door
            once = (AtomicAdd(GuiBlock, 0) = ThreadBlock)
        End If
        If AtomicAdd(GuiBlock, 0) = ThreadBlock Then Exit Do
        If last <> SHUT Then
            If Door <> 0 And mOwn <> 0 And mBusy = 0 Then If TakesHome() Then If AskHome(p) Then last = SHUT
        End If
        If last <> SHUT Then
            If CrossProc <> 0 Then If Shape <> 0 Then If r(12) = 0 Then r(12) = Shape: If ComCall(CrossProc, -1, CROSS_SEND, Shape, Frame, p + CR_CROSS) <> 0 Then CarryCall = 1: Exit Do
            If Push(p, Proc, Frame) Then CarryCall = 0: Exit Do
        End If
    Loop
    If offered Then
        k = AtomicAdd(mOffers, -1)
        SysWakeAll VarPtr(mOffers)
    End If
    If CarryCall = 1 Then ErrSet 430, "", "": Exit Function                    ' (an object that cannot go to another thread)
    If CarryCall <> 0 Then
        ' (this thread is the home by now: what it sent comes back)
        If r(12) <> 0 Then
            If ComCall(CrossProc, -1, CROSS_TAKE, Shape, Frame, p + CR_CROSS) <> 0 Then CarryCall = 1: ErrSet 430, "", ""
            k = ComCall(CrossProc, -1, CROSS_HAVE, Shape, Frame, p + CR_CROSS)
        End If
        If once And CarryCall = -1 Then
            ' (it became the home for this member. When that leaves no window, as Screen.Width does, the next thread that opens one must not wait for it)
            CarryInside 1
            CarryCall = ComCall(Proc, -1, ThreadBlock, Frame)
            CarryInside -1
            CarryRest
        End If
        Exit Function
    End If
    SysWaitWhile p + CR_DONE, 0, -1
    CarryCall = MemLong(p + CR_STATUS)
    k = 0
    If r(12) <> 0 Then k = ComCall(CrossProc, -1, CROSS_HAVE, Shape, Frame, p + CR_CROSS)
    If CarryCall = 1 Then
        ErrClear
        MemCopy ThreadBlock, p + CR_ERR, TB_ERRBYTES
    ElseIf CarryCall = 0 And k <> 0 Then
        CarryCall = 1
        ErrSet 430, "", ""
    End If
End Function

' There is no home, but the first thread has had windows: they come back to it if it takes them soon, which it does in DoEvents (TakeOffer). When it
' computes or waits it does not, and they go to the library's own thread, where they live. True: it did, and expects this thread's call.
Private Function Offer() As Boolean
    Dim k As Long
    k = AtomicAdd(mOffers, 1)
    If FormsGone <> 0 Then k = ComCall(FormsGone, -1)
    Offer = SysWaitWhile(VarPtr(mCalls), 0, 200)
    If Not Offer Then k = AtomicAdd(mOffers, -1)
End Function

' On the first thread, in DoEvents. It stays until the calls are there: they come at once.
Private Sub TakeOffer()
    Dim n As Long, i As Long
    FindHome mDoor
    If AtomicAdd(GuiBlock, 0) <> ThreadBlock Then Exit Sub
    For i = 1 To 20
        n = AtomicAdd(mOffers, 0)
        If n = 0 Then Exit For
        SysWaitWhile VarPtr(mOffers), n, 10
    Next
End Sub

' False: there is no home any more.
Private Function Push(ByVal P As LongLong, ByVal Proc As LongLong, ByVal Frame As LongLong) As Boolean
    Dim last As LongLong, k As Long
    MemLongLong(P + CR_PROC) = Proc
    MemLongLong(P + CR_FRAME) = Frame
    MemLongLong(P + CR_BLOCK) = ThreadBlock
    MemLong(P + CR_DONE) = 0
#If DebugBuild Then
    MemLong(P + CR_THREAD) = SysThreadId()
#End If
    ' (the home may do the call at once, before the ring, and let go: what rings must be there until then)
    k = AtomicAdd(mRinging, 1)
    Do
        last = AtomicAdd(mCalls, 0)
        If last = SHUT Then Exit Do
        MemLongLong(P + CR_NEXT) = last
    Loop Until AtomicCompareExchange(mCalls, P, last) = last
    If last = NONE Then Ring
    k = AtomicAdd(mRinging, -1)
    Push = last <> SHUT
End Function

Private Sub Ring()
    Dim k As Long
    If ProjectHomes Then
        SysLockEnter mGate
        RingOne ThreadBlock
        SysLockLeave mGate
        Exit Sub
    End If
    k = ComCall(mDoor, -1, DOOR_RING, 0)
End Sub

' The first thread wants to be the home, or the program ends, and the library's own one has no windows: True when that let go. It is gone then.
Private Function AskHome(ByVal P As LongLong) As Boolean
    If Not Push(P, 0, 0) Then AskHome = True: Exit Function
    SysWaitWhile P + CR_DONE, 0, -1
    If MemLong(P + CR_STATUS) = 0 Then Exit Function
    SysThreadWait mThread
    SysThreadClose mThread
    AskHome = True
End Function

Private Sub FindHome(ByVal Door As LongLong)
    Dim k As Long, h As LongLong
    SysLockEnter mGate
    If AtomicAdd(mCalls, 0) = SHUT Then
        mDoor = Door
        If TakesHome() Then
            k = AtomicExchange(GuiBlock, ThreadBlock)
            k = ComCall(Door, -1, DOOR_OPEN, 0)
            h = AtomicExchange(mCalls, NONE)
            If AtomicAdd(mOffers, 0) <> 0 Then SysWakeAll VarPtr(mCalls)
        Else
            mStarted = 0
            mThread = SysThreadCreate(AddressOf OwnHome, 0)
            If mThread = 0 Then SysLockLeave mGate: RaiseNumber 7
            SysWaitWhile VarPtr(mStarted), 0, -1
        End If
    End If
    SysLockLeave mGate
End Sub

' The library's own thread for the windows. It stays when the last window is closed, for the next one, and ends with the program or when the
' first thread wants to be the home.
Private Function OwnHome(ByVal Nothing_ As LongLong) As Long
    Dim k As Long, was As LongLong
    SysThreadReady
    MemLong(ThreadBlock + TB_COM) = 2                                       ' (windows need COM's way of the first thread)
    mOwn = ThreadBlock
    was = AtomicExchange(GuiBlock, ThreadBlock)
    k = ComCall(mDoor, -1, DOOR_OPEN, 0)
    was = AtomicExchange(mCalls, NONE)
    k = AtomicExchange(mStarted, 1)
    SysWakeAll VarPtr(mStarted)
    Do
        k = ComCall(mDoor, -1, DOOR_NEXT, -1)
        SeeBusy
        If mAsker <> 0 Then
            was = mAsker
            mAsker = 0
            If LetGo() Then
                Done was, 1
                Exit Do
            End If
            Done was, 0
        End If
    Loop
    SysThreadLeave
End Function

Private Sub SeeBusy()
    Dim n As Long
    If mOwn = 0 Then Exit Sub
    n = IIf(ComCall(mDoor, -1, DOOR_COUNT, 0) > 0, 1, 0)
    If AtomicExchange(mBusy, n) <> n And n = 0 Then SysWakeAll VarPtr(mBusy)
End Sub

' This thread is the home no longer, if it has no window and nobody waits for it.
Private Function LetGo() As Boolean
    Dim k As Long, was As LongLong
    If ComCall(mDoor, -1, DOOR_COUNT, 0) > 0 Or mWaiting <> 0 Then Exit Function
    SysLockEnter mGate
    If AtomicCompareExchange(mCalls, SHUT, NONE) = NONE Then
        Do
            k = AtomicAdd(mRinging, 0)
            If k <> 0 Then SysWaitWhile VarPtr(mRinging), k, 1
        Loop Until k = 0
        k = ComCall(mDoor, -1, DOOR_CLOSE, 0)
        mOwn = 0
        was = AtomicExchange(GuiBlock, 0^)
        LetGo = True
    End If
    SysLockLeave mGate
End Function

' The home begins (1) or ends (-1) a message.
Public Sub CarryInside(ByVal Way As Long)
    mInside = mInside + Way
End Sub

' The program's first thread is between two things that it did with windows. When it has none left it is the home no longer, so the next thread that
' opens one does not wait for it.
Public Sub CarryRest()
    If ProjectHomes Then
        If HomeNumber <> 0 Then CarryServe
        Exit Sub
    End If
    If AtomicAdd(mOffers, 0) <> 0 Then If TakesHome() Then TakeOffer
    If mOwn <> 0 Or mServing <> 0 Or mInside <> 0 Or mDoor = 0 Then Exit Sub
    If AtomicAdd(GuiBlock, 0) <> ThreadBlock Then Exit Sub
    Do
        CarryServe
        If ComCall(mDoor, -1, DOOR_COUNT, 0) > 0 Then Exit Do
    Loop Until LetGo()
End Sub

' A window is made on this thread, which must be the home (its last window went in the middle of the same statement, and with it the home).
Public Sub CarryClaim(ByVal Door As LongLong)
    Dim n As LongLong
    If ProjectHomes Then
        n = CarryOwner(Door)
        mOpen = 1
        Exit Sub
    End If
    If AtomicAdd(mCalls, 0) = SHUT Then FindHome Door
    If mOwn = 0 Then If TakesHome() Then If AtomicAdd(GuiBlock, 0) = ThreadBlock Then mPast = 1
End Sub

Private Sub Done(ByVal P As LongLong, ByVal Status As Long)
    Dim k As Long, n As LongLong
    If ProjectHomes Then n = MemLongLong(P + CR_NUMBER)
    MemLong(P + CR_STATUS) = Status
    ' (after this P may be gone; the wake uses only its address)
    k = AtomicExchange(MemLong(P + CR_DONE), 1)
    SysWakeAll P + CR_DONE
    If ProjectHomes Then
        If n <> 0 Then
            SysLockEnter mGate
            n = BlockOf(n)
            If n <> 0 Then RingOne n
            SysLockLeave mGate
        End If
    End If
End Sub

' On the home: does what other threads wait for. It may be called in the middle of such a call, by the loop of a modal form for example.
' Those that come meanwhile ring again: threads that call without a pause do not keep the home here.
Public Sub CarryServe()
    Dim p As LongLong, n As Long, was As LongLong
    p = AtomicAdd(mCalls, 0)
    If p = SHUT Or (p = NONE And mWaiting = 0) Then Exit Sub
    SeeCalls
    p = mWaiting
    Do While p <> 0
        n = n + 1
        p = MemLongLong(p + CR_NEXT)
    Loop
    was = CarryTurn
    CarryTurn = 0                                                           ' (a call may run a loop of its own)
    Do While n > 0
        n = n - 1
        p = mWaiting
        If p = 0 Then Exit Do
        mWaiting = MemLongLong(p + CR_NEXT)
        If MemLongLong(p + CR_PROC) = 0 Then
            If mServing = 0 And mAsker = 0 And mOwn <> 0 Then mAsker = p Else Done p, 0
        Else
            If mWaiting <> 0 Then Ring                                      ' (this one may run a loop of its own)
            DoCall p
        End If
    Loop
    CarryTurn = was
    If mWaiting <> 0 Then Ring
End Sub

' DoEvents where other threads use the windows: 10 milliseconds for them, then it goes on with the program.
Public Sub CarryEvents()
    Dim was As LongLong
    If AtomicAdd(GuiBlock, 0) <> ThreadBlock Then SysDoEvents: Exit Sub
    was = CarryTurn
    CarryTurn = SysMilliseconds() + 10
    SysDoEvents
    CarryTurn = was
End Sub

Private Sub DoCall(ByVal P As LongLong)
    Dim status As Long, kept(0 To 5) As LongLong, k As Long
#If DebugBuild Then
    Dim debugged(0 To 3) As LongLong
    DebugLend MemLongLong(P + CR_BLOCK), MemLong(P + CR_THREAD), VarPtr(debugged(0))
#End If
    MemCopy VarPtr(kept(0)), ThreadBlock, TB_ERRBYTES                       ' (an error of what the home does itself now stays as it is)
    NoError
    mServing = mServing + 1
    Lend MemLong(MemLongLong(P + CR_BLOCK) + TB_LOCKER)
    If MemLongLong(P + CR_SHAPE) <> 0 Then k = ComCall(CrossProc, -1, CROSS_TAKE, MemLongLong(P + CR_SHAPE), MemLongLong(P + CR_FRAME), P + CR_CROSS)
    If k = 0 Then
        If BeforeCall <> 0 Then k = ComCall(BeforeCall, -1)
        status = ComCall(MemLongLong(P + CR_PROC), -1, ThreadBlock, MemLongLong(P + CR_FRAME))
    Else
        status = 1
        ErrSet 430, "", ""
    End If
    If MemLongLong(P + CR_SHAPE) <> 0 Then
        k = ComCall(CrossProc, -1, IIf(status = 0, CROSS_RETURN, CROSS_BACK), MemLongLong(P + CR_SHAPE), MemLongLong(P + CR_FRAME), P + CR_CROSS)
        If k <> 0 And status = 0 Then status = 1: ErrSet 430, "", ""
    End If
    mLentCount = mLentCount - 1
    mServing = mServing - 1
    If status = 1 Then
        MemCopy P + CR_ERR, ThreadBlock, TB_ERRBYTES
    Else
        ErrClear
    End If
    MemCopy ThreadBlock, VarPtr(kept(0)), TB_ERRBYTES
#If DebugBuild Then
    DebugTakeBack VarPtr(debugged(0))
#End If
    SeeBusy
    Done P, status
End Sub

#If DebugBuild Then
' The program is stopped, and so is the home: it does only what the debugger wants to know through another thread.
Public Sub CarryForDebugger()
    Dim p As LongLong, last As LongLong
    If AtomicAdd(GuiBlock, 0) <> ThreadBlock Then Exit Sub
    If AtomicAdd(mCalls, 0) = SHUT Then Exit Sub
    SeeCalls
    p = mWaiting
    Do While p <> 0
        If MemLongLong(p + CR_PROC) <> 0 Then If DebugAsks(MemLong(p + CR_THREAD)) Then Exit Do
        last = p
        p = MemLongLong(p + CR_NEXT)
    Loop
    If p <> 0 Then
        If last = 0 Then mWaiting = MemLongLong(p + CR_NEXT) Else MemLongLong(last + CR_NEXT) = MemLongLong(p + CR_NEXT)
        DoCall p
        If mWaiting <> 0 Then Ring                     ' (a loop of the call's own may have used up the ring of one that still waits; without a call done, none is used up)
    End If
End Sub
#End If

' Takes the calls that came in over to those that wait.
Private Sub SeeCalls()
    Dim p As LongLong, n As LongLong, first As LongLong
    p = AtomicExchange(mCalls, NONE)
    Do While p <> NONE
        n = MemLongLong(p + CR_NEXT)
        MemLongLong(p + CR_NEXT) = first
        first = p
        p = n
    Loop
    If mWaiting = 0 Then
        mWaiting = first
    ElseIf first <> 0 Then
        p = mWaiting
        Do While MemLongLong(p + CR_NEXT) <> 0
            p = MemLongLong(p + CR_NEXT)
        Loop
        MemLongLong(p + CR_NEXT) = first
    End If
End Sub

' What the block says of an error belongs to somebody else now: it is not freed.
Private Sub NoError()
    Dim i As Long
    For i = 0 To TB_ERRBYTES - 8 Step 8
        MemLongLong(ThreadBlock + i) = 0
    Next
End Sub

' ---------------------------------------------------------------- waiting

' SysWaitWhile for the home, which draws its windows and works for others meanwhile. Clicks, keys and timers stay in the queue: here, and only here
' (owner's choice; with DOOR_NEXT they would come through).
Public Function CarryWait(ByVal Address As LongLong, ByVal Value As Long, ByVal Milliseconds As Long) As Boolean
    Dim last As LongLong, remain As Long, k As Long
    remain = -1
    If Milliseconds > 0 Then last = SysMilliseconds() + Milliseconds
    k = AtomicAdd(HomeWaits, 1)
    Do
        If AtomicAdd(MemLong(Address), 0) <> Value Then CarryWait = True: Exit Do
        CarryServe
        If AtomicAdd(MemLong(Address), 0) <> Value Then CarryWait = True: Exit Do
        If Milliseconds >= 0 Then
            If Milliseconds > 0 Then remain = last - SysMilliseconds()
            If Milliseconds = 0 Or remain <= 0 Then Exit Do
        End If
        k = ComCall(mDoor, -1, DOOR_WAIT, remain)
    Loop
    k = AtomicAdd(HomeWaits, -1)
    CarryRest
End Function

' Something changed that the home may be waiting for (HomeWaits).
Public Sub CarryTell()
    Dim k As Long
    If ProjectHomes Then
        SysLockEnter mGate
        For k = 0 To mHomeCount - 1
            RingOne mHomeBlock(k)
        Next
        SysLockLeave mGate
        Exit Sub
    End If
    k = AtomicAdd(mRinging, 1)
    If AtomicAdd(mCalls, 0) <> SHUT Then Ring
    k = AtomicAdd(mRinging, -1)
End Sub

Private Sub Lend(ByVal Number As Long)
    If mLentCount = mLentRoom Then
        mLentRoom = mLentRoom * 2 + 8
        ReDim Preserve mLent(0 To mLentRoom - 1)
    End If
    mLent(mLentCount) = Number
    mLentCount = mLentCount + 1
End Sub

' The lock of thread Number counts as this one's: that thread waits for what the home does now, so nobody else could ever open it.
Public Function CarryLent(ByVal Number As Long) As Boolean
    Dim i As Long
    If Number = 0 Then Exit Function
    If ThreadBlock <> GuiBlock Then Exit Function
    For i = 0 To mLentCount - 1
        If mLent(i) = Number Then CarryLent = True: Exit Function
    Next
    For i = 0 To UBound(mAbroad)
        If mAbroad(i) = Number Then CarryLent = True: Exit Function
    Next
End Function

' This thread calls an object of another program. That may be one of the home, which it waits for then as in a carried call: its locks are lent too. The place
' that CarryBack gets, -1: it has no lock, or is the home itself.
Public Function CarryAbroad() As Long
    Dim n As Long, i As Long
    CarryAbroad = -1
    n = MemLong(ThreadBlock + TB_LOCKER)
    If n = 0 Or GuiBlock = 0 Or GuiBlock = ThreadBlock Then Exit Function
    Do
        For i = 0 To UBound(mAbroad)
            If AtomicCompareExchange(mAbroad(i), n, 0) = 0 Then
                CarryAbroad = i
                If AtomicAdd(HomeWaits, 0) <> 0 Then CarryTell
                Exit Function
            End If
        Next
        SysWaitWhile VarPtr(mAbroad(0)), AtomicAdd(mAbroad(0), 0), 1        ' (more threads than places)
    Loop
End Function

Public Sub CarryBack(ByVal Place As Long)
    Dim k As Long
    If Place >= 0 Then k = AtomicExchange(mAbroad(Place), 0)
End Sub

' ---------------------------------------------------------------- the end

' After Main: until no thread runs and no window is open. The library's own thread ends too, before what it uses goes.
Public Sub CarryEnd()
    Dim k As Long, r(0 To 11) As LongLong
    If ProjectHomes Then
        If HomeNumber <> 0 Then
            Do While ThreadsRunning()
                k = ComCall(mDoor, -1, DOOR_NEXT, 20)
            Loop
        End If
        ThreadsWait
        Exit Sub
    End If
    Do
        If AtomicAdd(GuiBlock, 0) = ThreadBlock Then
            ' (a thread tells before it is quite gone, so it is also asked now and then)
            Do While ThreadsRunning() Or ComCall(mDoor, -1, DOOR_COUNT, 0) > 0
                k = ComCall(mDoor, -1, DOOR_NEXT, IIf(ThreadsRunning(), 20, -1))
            Loop
        End If
        mPast = 0
        ThreadsWait
        If mOwn <> 0 Then
            SysWaitWhile VarPtr(mBusy), 1, -1
            If Not ThreadsRunning() Then If AskHome(VarPtr(r(0))) Then Exit Do
        ElseIf Not ThreadsRunning() Then
            Exit Do
        End If
    Loop
End Sub
