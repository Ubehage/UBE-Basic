Attribute VB_Name = "Carry"
' Windows belong to the thread that made them. Each thread has those that it loads: it is their home. What another thread does with a form or a
' control is carried to that thread, and the other one waits (compiler/DESIGN.md "Forms and threads"). The compiler writes the calls of CarryHome
' into the members that need it, and only into programs with a second thread (ProjectCarried).
'
' The windows of a thread are known by one procedure, their door: Door(What, Milliseconds), called through its address. It can be that of any kind of
' windows (FormData.FormDoor is the one of std-lib's own forms).
Option Explicit

Public Const DOOR_OPEN As Long = 0        ' this thread is a home from now on
Public Const DOOR_RING As Long = 2        ' on any thread, under mGate: the home whose block is RingBlock is to call CarryServe soon, in whatever loop it is
Public Const DOOR_WAIT As Long = 3        ' waits until it rings, something is to be drawn (which it does) or Milliseconds are over (-1: no limit)
Public Const DOOR_NEXT As Long = 4        ' handles the next message of any kind; waits for it as long as that
Public Const DOOR_FIRST As Long = 7       ' DoorObject is a form: what must be loaded before it is, and its address is put there (0: nothing). 1: an error
Public Const DOOR_LOOSE As Long = 8       ' 1: the form DoorObject is not loaded
Public Const DOOR_POINT As Long = 10      ' as DOOR_RING: that home is to look which mouse pointer it has to show
Public Const DOOR_CLOSE As Long = 12      ' as DOOR_RING: that home is to unload all its forms, which have been asked
Public Const DOOR_PAINT As Long = 11      ' the windows whose Paint events waited are painted again

' What CrossProc is asked, and the kinds of arguments that may be objects of other programs (CodeGen.CarryAway writes them).
Public Const CROSS_SEND As Long = 0       ' the caller: they go to the other thread
Public Const CROSS_TAKE As Long = 1       ' that one takes them
Public Const CROSS_RETURN As Long = 2     ' and sends back what it gives
Public Const CROSS_HAVE As Long = 3       ' the caller has that
Public Const CROSS_WAIT As Long = 4       ' the home waits
Public Const CROSS_TELLS As Long = 5      ' the window At is ADO's for its events: 1
Public Const CROSS_NOW As Long = 7        ' what ADO has to tell this thread is told now; the Boolean at At is True meanwhile
Public Const CROSS_BACK As Long = 6       ' as CROSS_RETURN, but there is no result
Public Const CROSS_CHAIN As Long = 9      ' what this thread does now belongs to the chain of COM's calls whose 16 bytes are written to At
Public Const CROSS_NEAR As Long = 11      ' the object Shape, which COM lets other threads use, as the interface At for this one, to Records: the HRESULT
Public Const CROSS_GIVE As Long = 12      ' the thread that CallNew starts gets the arguments at At (Runtime.ThreadArgs)
Public Const CROSS_ARRIVE As Long = 13    ' and has them
Public Const CROSS_GONE As Long = 14      ' this thread ends
Public Const CROSS_HOME As Long = 15      ' this thread has windows, and uses COM
Public Const CROSS_LEFT As Long = 16      ' this thread's variables are gone too
Public Const CROSS_KEEP As Long = 17      ' the object at At, as the interface Shape, is stored where other threads can get at it (SysCross.KeepFree)
Public Const CROSS_VALUE As Long = 0      ' (added together)
Public Const CROSS_VARIANT As Long = 1
Public Const CROSS_REF As Long = 2
Public Const CROSS_RESULT As Long = 4
Public Const CROSS_ARRAY As Long = 8
Public Const CROSS_RECORD As Long = 16
Public Const CROSS_TEXT As Long = 32      ' a String: only freed when the member cannot be called
Public BeforeCall As LongLong             ' what the home does before each call: Feeds.CatchUpAll, once an ADO Recordset is shown
Private PerFormThread mLook As Long       ' 1: this home is to do that soon, without a call: another thread has heard of something that is for it (CarryLook)
Public CrossProc As LongLong              ' SysCross.CrossObjects, once a thread uses COM
Public ComDoor As LongLong                ' SysCross.CallDoor: that of a thread which has no windows, but objects that COM calls

' A node: a piece of work that this thread does for somebody who waits for it. Whoever looks for the holder of a lock goes along them (compiler/DESIGN.md
' "Locks and calls from others"). All that stand in a chain belong to threads that wait, so nothing in it changes meanwhile.
Private Const NO_BLOCK As Long = 0        ' LongLong: the thread block of who waits
Private Const NO_UNDER As Long = 8        ' LongLong: the node that one was in the middle of when it began to wait, 0: none
Private Const NO_OUTER As Long = 16       ' LongLong: the node below this one on the stack of the thread that does the work
Private Const NO_WORD As Long = 24        ' LongLong: of an event of a modal form: what the caller of Show waits at (WORD_)
Private Const NO_APART As Long = 32       ' Long: 1: it was let in only to end a circle; the locks below it are not for it
Private Const NO_LOCKED As Long = 36      ' Long: 1: who waits has a lock, or works for somebody who has one
Private Const NO_THREAD As Long = 40      ' Long: the system's number of the thread that waits

' A call, on the stack of the thread that waits for it. It begins with its node.
Private Const CR_NEXT As Long = 48        ' LongLong: the one that came before it
Private Const CR_PROC As Long = 56        ' LongLong: Proc(block, frame) calls the member
Private Const CR_FRAME As Long = 64       ' LongLong: the member's arguments, the object first
Private Const CR_DONE As Long = 72        ' Long: 1 when it is done
Private Const CR_STATUS As Long = 76      ' Long: what the member returned, or BOUNCED; before that 1 when it needs no window (Class_Terminate)
Private Const CR_ERR As Long = 80         ' the member's error (TB_ERRBYTES)
Private Const CR_STATE As Long = 128      ' Long: how far the home is with it: a CALL_
Private Const CR_SHAPE As Long = 136      ' LongLong: which arguments may be objects of other programs (CodeGen.CrossShape), 0 none
Private Const CR_CROSS As Long = 144      ' LongLong: and those that are on their way (SysCross)
Private Const CR_NUMBER As Long = 152     ' LongLong: the number of who waits, when that is a home and to be rung
Private Const CR_SLOT As Long = 160       ' LongLong: where the object has the number of its home
Private Const CR_TO As Long = 168         ' LongLong: the thread block of the home
Private Const CR_CHAIN As Long = 176      ' 16 bytes: the chain of COM's calls that it comes from, 0 without COM
Private Const CR_TOP As Long = 23

Private Const CALL_NEW As Long = 0        ' the home has not looked at it
Private Const CALL_SEEN As Long = 1       ' it has
Private Const CALL_HELD As Long = 2       ' and holds it back: a lock
Private Const CALL_PAPER As Long = 3      ' or a document of its printer
Private Const CALL_BEGUN As Long = 4

' What a thread waits for, on its stack (mWaits). A wait in the middle of another one on the same thread comes before that one.
Private Const WA_NEXT As Long = 0
Private Const WA_BLOCK As Long = 8        ' LongLong: its thread block
Private Const WA_TARGET As Long = 16      ' LongLong: by kind: the call, the word, the number of the thread, the address of the lock's owner
Private Const WA_KIND As Long = 24        ' Long: a WAIT_
Private Const WA_BUSY As Long = 28        ' Long: 1: it does a call at this moment, so it does not wait
Private Const WA_THREAD As Long = 32      ' Long: the system's number of the thread
Private Const WA_CHAIN As Long = 40       ' 16 bytes: the chain of COM's calls that it is in
Private Const WA_TOP As Long = 6

Public Const WAIT_OTHER As Long = 0       ' something that no thread of the program is known for
Public Const WAIT_CALL As Long = 1
Public Const WAIT_THREAD As Long = 2
Public Const WAIT_LOCK As Long = 3
Public Const WAIT_WORD As Long = 4

Private Const BOUNCED As Long = 77        ' the object is no longer that home's: look again

Private Const TB_ERRBYTES As Long = 48    ' the program's Err is there in the thread block (Runtime)

Public Const OBJ_HOME As Long = 40        ' where an object has the number of its home (Compilation.LayoutFields)
' What it stands on is plain memory too, so that it can be found under mGate without a use of any object:
Private Const OBJ_ON As Long = 48         ' the form or UserControl that a control is on, the control that a UserControl is in, a form itself; 0: nothing
Private Const OBJ_NEXT As Long = 56       ' of what is on a form: the next one there; of a form or a UserControl: the first one on it
Private Const NOBODY As LongLong = 1      ' there: no thread's
Private Const NONE As LongLong = 1        ' in mCalls: no call waits

' What a thread waits for that shows a form of another one modally, on its own stack.
Private Const WORD_NEXT As Long = 0       ' LongLong: the home's next one
Private Const WORD_FORM As Long = 8       ' LongLong: the form
Public Const WORD_GIVEN As Long = 16      ' Long: 1: it is closed or hidden, and its events are over
Private Const WORD_DUE As Long = 20       ' Long: 1: it is closed or hidden
Private Const WORD_BLOCK As Long = 24     ' LongLong: the thread block of who waits, and the call that one was in the middle of
Private Const WORD_LEVEL As Long = 32
Private Const WORD_TO As Long = 40        ' LongLong: the thread block of the form's home
Private Const WORD_LOCKED As Long = 48    ' Long, both: as in a node
Private Const WORD_THREAD As Long = 52
Public Const WORD_TOP As Long = 6

' What the library is busy with on a thread's stack (UseForm), and what an event of the program runs in (EventComes). It is written in the stack of who calls.
Private Const US_NEXT As Long = 0
Private Const US_ROOT As Long = 8         ' LongLong: the form, counted, or 0
Private Const US_ALSO As Long = 16        ' LongLong: others that events in it were of: blocks with the next one and the form, counted
Private Const US_EVENT As Long = 24       ' Long: 1: code of the program runs in it
Public Const USE_TOP As Long = 3
Private Const US_OPEN As Long = 28        ' Long, and the rest: what stood in CarryOpen, CarryTurn and mTop before the event
Private Const US_TURN As Long = 32
Private Const US_WAIT As Long = 40
Private Const US_NODE As Long = 48        ' the node, when the form is shown for another thread
Private Const US_CHAIN As Long = 96       ' 16 bytes: what mChain was
Private Const US_HELD As Long = 112       ' and what HeldLocks was
Public Const EVENT_TOP As Long = 14       ' (CodeGen.EVENT_BYTES: the compiler makes room for it)

Private Type ComChain                     ' (not an array: that one would not be in the thread block itself)
    A As LongLong
    B As LongLong
End Type

Private PerFormThread mWords As LongLong
Private mAnyDoor As LongLong             ' one of them
Private PerFormThread mJobs As LongLong   ' the printers in whose document this thread is: blocks with the next one and the object
Public JobEnd As LongLong                 ' PrintData.JobsEnd: ends the document of the printer at its argument
Private mGate As LongLong                 ' held while numbers, the list of homes and the queues are changed or looked at together. A leaf: no waiting, no code of the program in it
Private PerFormThread mCalls As LongLong  ' the newest call that the home has not seen yet; the others hang on it
Private PerFormThread mWaiting As LongLong              ' the calls that it has seen, the oldest first
Private PerFormThread mDoor As LongLong
Private PerFormThread mNow As LongLong    ' the call that this thread is in the middle of, 0: none
Private PerFormThread mUses As LongLong   ' the forms that code of the library is busy with on this thread's stack (UseForm)
Private PerFormThread mStops As LongLong  ' the forms of this thread that wait for modal ones of others: blocks with the next one, the form, the modal one
Private PerFormThread mStopsOf As LongLong                ' this thread's modal forms that forms of others wait for: the next one, the modal one, the form (counted)
Public PerFormThread CarryTurn As LongLong              ' the home is in DoEvents, which serves until then (SysMilliseconds); 0: it is not
Private PerFormThread mAwaits As LongLong ' the address that this home waits at (WaitWhile)
Private mEnlisted As Long                 ' how many homes do

Public PerFormThread CarryWindows As Long ' 1: this thread has or had a form or a document of its own: to COM it is an apartment of its own (SysCross.HomeApart)
Public PerFormThread HomeNumber As LongLong             ' this thread's, 0: it has no windows. No later thread gets it again
Private PerFormThread mOpen As Long       ' 1: this thread has its hidden window
Private PerFormThread mThread As Long     ' the system's number of this home's thread
Private PerFormThread mTop As LongLong    ' what this thread waits for (WA_), 0: it does not, or runs code of the program meanwhile
Private mWaits As LongLong                ' what each thread waits for, the newest first (under mGate)
Private mHeldCount As Long                ' how many calls are held back because of locks
Public PerFormThread CarryOpen As Long    ' 1: a loop of the program's own takes the messages (DoEvents, a modal form, after Main): all calls are done in it
Private PerFormThread mAlone As Long     ' > 0: calls of others wait as with a lock (CarryAlone)
Public PerFormThread HeldLocks As LongLong              ' the locks that this thread has (ObjectLocks)
Private PerFormThread mInherits As Long   ' how many of the calls that this thread does are for somebody who has a lock
Public PerFormThread CarryApart As Long   ' how many of them were let in only to end a circle
Private PerFormThread mPaintLate As Long  ' 1: a Paint event waits for the locks
Private PerFormThread mChain As ComChain      ' the chain of COM's calls that this thread is in, as others may read it; 0 without COM
Private mHomeBlock() As LongLong
Private mHomeOf() As LongLong
Private mHomeCount As Long
Private mLastHome As LongLong
Private PerFormThread mOver As Long       ' the program ends: 1: the forms of this thread are being unloaded, 2: they have been
Private PerFormThread mInBox As Long      ' 1: this thread only waits for that (CarryOver)
Private mOverProc As LongLong             ' what does it (CarryEnds); 0: the program does not end
Private PerFormThread mInUnload As Long   ' how many of its forms are in Unload
Private mOverSteps As Long                ' changes with both
Private Const OVER_WAIT As Long = 5000
Public RingBlock As LongLong
Public PerFormThread DoorObject As LongLong
Public PerFormThread DoorNumber As LongLong
Public PerFormThread DoorSource As String               ' DOOR_FIRST: of the error that came, whose number is DoorNumber
Public PerFormThread DoorText As String

' ---------------------------------------------------------------- homes

' The number of this thread, which is a home from now on.
Public Function CarryOwner(ByVal Door As LongLong) As LongLong
    Dim was As LongLong, k As Long
    If HomeNumber <> 0 Then
        If mDoor = ComDoor And Door <> ComDoor Then
            ' (it gets windows now)
            SysLockEnter mGate
            mDoor = Door
            SysLockLeave mGate
            mAnyDoor = Door
            k = ComCall(Door, -1, DOOR_OPEN, 0)
        End If
    Else
        mDoor = Door
        If Door <> ComDoor Then mAnyDoor = Door
        mThread = SysThreadId()
        CarryChain VarPtr(mChain)
        k = ComCall(Door, -1, DOOR_OPEN, 0)
        was = AtomicExchange(mCalls, NONE)
        SysLockEnter mGate
        If mHomeCount = 0 Then
            ReDim mHomeBlock(0 To 7): ReDim mHomeOf(0 To 7)
            If mLastHome = 0 Then mLastHome = NOBODY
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

' A window is made on this thread.
Public Sub CarryClaim(ByVal Door As LongLong)
    Dim n As LongLong
    n = CarryOwner(Door)
    mOpen = 1
End Sub

' Its thread block, 0: the thread has ended. (Under mGate.)
Private Function BlockOf(ByVal Number As LongLong) As LongLong
    Dim i As Long
    For i = 0 To mHomeCount - 1
        If mHomeOf(i) = Number Then BlockOf = mHomeBlock(i): Exit Function
    Next
End Function

' (Under mGate.)
Private Sub RingOne(ByVal Block As LongLong)
    Dim k As Long
    RingBlock = Block
    k = ComCall(MemLongLong(VarPtr(mDoor) + Block - ThreadBlock), -1, DOOR_RING, 0)
End Sub

Private Sub RingMe()
    SysLockEnter mGate
    RingOne ThreadBlock
    SysLockLeave mGate
End Sub

' All homes but this one get that What of the door.
Public Sub TellHomes(ByVal What As Long)
    Dim i As Long, k As Long
    SysLockEnter mGate
    For i = 0 To mHomeCount - 1
        If mHomeBlock(i) <> ThreadBlock Then
            RingBlock = mHomeBlock(i)
            k = ComCall(MemLongLong(VarPtr(mDoor) + RingBlock - ThreadBlock), -1, What, 0)
        End If
    Next
    SysLockLeave mGate
End Sub

' (The end of the program.) Proc(block, frame) is called on each other home, one after the other, while it gives 1 at the third LongLong of the frame: 0, A, and that. True: all did.
Public Function AskHomes(ByVal Proc As LongLong, ByVal A As LongLong) As Boolean
    Dim last As LongLong, n As LongLong, i As Long, f(0 To 2) As LongLong
    Do
        n = 0
        SysLockEnter mGate
        For i = 0 To mHomeCount - 1
            If mHomeOf(i) > last And mHomeOf(i) <> HomeNumber Then If n = 0 Or mHomeOf(i) < n Then n = mHomeOf(i)
        Next
        SysLockLeave mGate
        If n = 0 Then AskHomes = True: Exit Function
        last = n
        f(0) = 0: f(1) = A: f(2) = 1
        If SendTo(Proc, VarPtr(f(0)), mDoor, 0, VarPtr(n), n) = 1 Then ErrClear                ' (it has ended meanwhile)
    Loop While f(2) <> 0
End Function

' This thread ends, its forms are closed: nobody can ask it any more; what came until then is done.
Public Sub CarryLeave()
    Dim i As Long
    JobsOver
    LocksLeft
    ' (before the last calls are done: nobody is to ask this thread through COM while it does them)
    If CrossProc <> 0 Then i = ComCall(CrossProc, -1, CROSS_GONE, 0, 0, 0)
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
    mOver = 0
    OverStep
    ' (what comes now begins anew: Class_Terminate of an object that is freed after this may load a form, and a thread of a host may come back)
    HomeNumber = 0
    CarryWindows = 0
    mOpen = 0
    mChain.A = 0: mChain.B = 0
End Sub

' The documents that this thread has begun are ended.
Private Sub JobsOver()
    Dim k As Long
    Do While mJobs <> 0
        k = ComCall(JobEnd, -1, MemLongLong(mJobs + 8))
    Loop
End Sub

' ---------------------------------------------------------------- a member that is called on another thread, or while its object is nobody's

' Called at the start of a member when Slot does not have this thread's number. -1: this thread is to do it itself. Door 0: the object needs no window; when it
' is nobody's, or its thread has ended or has no window, whoever asks does it. Shape: which arguments may be objects of other programs.
Public Function CarryHome(ByVal Proc As LongLong, ByVal Frame As LongLong, ByVal Door As LongLong, ByVal Shape As LongLong, ByVal Slot As LongLong) As Long
    Dim n As LongLong, root As LongLong
    Do
        n = AtomicAdd(MemLongLong(Slot), 0)
        If n = HomeNumber And n <> 0 Then CarryHome = -1: Exit Function
        If n = NOBODY Or n = 0 Then
            If Door = 0 Then CarryHome = -1: Exit Function
            root = Claim(MemLongLong(Frame), Slot, Door)
            If root = -1 Then CarryHome = 1: ErrSet DoorNumber, DoorSource, DoorText: Exit Function
            If root <> 0 Then CarryHome = Here(Proc, Frame, root): Exit Function
        Else
            CarryHome = SendTo(Proc, Frame, Door, Shape, Slot, n)
            If CarryHome <> BOUNCED Then Exit Function
        End If
    Loop
End Function

' The object at Obj is nobody's. This thread gets it, with the form that it is on: gives that (or the object, when it is on none), counted. 0: another one has it
' by now, as Slot says. -1: an error.
Private Function Claim(ByVal Obj As LongLong, ByVal Slot As LongLong, ByVal Door As LongLong) As LongLong
    Dim me1 As LongLong, root As LongLong, first As LongLong, n As LongLong, k As Long, alone As Boolean
    me1 = CarryOwner(Door)
    SysLockEnter mGate
    root = RootAt(Obj, alone)
    alone = Not alone
    ' (it is just going, and its last use is here)
    If root = 0 Then MemLongLong(Slot) = me1
    SysLockLeave mGate
    If root = 0 Then Exit Function
    If Not alone Then
        ' (a child of an MDI form is where that one is, which is loaded before it)
        DoorObject = root
        k = ComCall(Door, -1, DOOR_FIRST, 0)
        first = DoorObject
        If k <> 0 Then ObjRelease root: Claim = -1: Exit Function
    End If
    SysLockEnter mGate
    n = MemLongLong(root + OBJ_HOME)
    ' (the number of a thread that has ended: nobody has the object)
    If n <> NOBODY Then If BlockOf(n) = 0 Then n = NOBODY
    If n = NOBODY Then
        n = me1
        If first <> 0 Then n = MemLongLong(first + OBJ_HOME)
        If n <> NOBODY Then If BlockOf(n) = 0 Then n = NOBODY
        If n <> NOBODY Then
            MemLongLong(root + OBJ_HOME) = n
            If Not alone Then GiveAll root, n
        End If
    End If
    If MemLongLong(Slot) = NOBODY Or BlockOf(MemLongLong(Slot)) = 0 Then MemLongLong(Slot) = n
    SysLockLeave mGate
    If n <> me1 Then ObjRelease root: Exit Function
    Claim = root
    If CarryWindows <> 0 Then Exit Function
    CarryWindows = 1
    If CrossProc <> 0 Then If (MemLong(ThreadBlock + TB_COM) And 1) <> 0 Then k = ComCall(CrossProc, -1, CROSS_HOME, 0, 0, 0)
End Function

' The member is done here, on the object that this thread has just got. Root is counted: that is given back.
Private Function Here(ByVal Proc As LongLong, ByVal Frame As LongLong, ByVal Root As LongLong) As Long
    Dim u(0 To USE_TOP) As LongLong
    UseForm VarPtr(u(0)), Root
    ObjRelease Root
    Here = ComCall(Proc, -1, ThreadBlock, Frame)
    FormUsed VarPtr(u(0))
End Function

' The member is done by the home with the number Owner.
Private Function SendTo(ByVal Proc As LongLong, ByVal Frame As LongLong, ByVal Door As LongLong, ByVal Shape As LongLong, ByVal Slot As LongLong, ByVal Owner As LongLong) As Long
    Dim r(0 To CR_TOP) As LongLong, p As LongLong, b As LongLong, last As LongLong, k As Long, goes As Boolean, moved As Boolean
    p = VarPtr(r(0))
    SysLockEnter mGate
    b = BlockOf(Owner)
    moved = (MemLongLong(Slot) <> Owner)
    ' (its thread has ended, and with it all of its forms: nobody has it)
    If b = 0 And Not moved And Door <> 0 Then MemLongLong(Slot) = NOBODY: moved = True
    If b <> 0 Then goes = (Door <> 0 Or MemLong(VarPtr(mOpen) + b - ThreadBlock) <> 0)
    SysLockLeave mGate
    If moved Then SendTo = BOUNCED: Exit Function           ' (its thread gave it up since, and may have ended)
    If Not goes Then SendTo = -1: Exit Function
    r(CR_SHAPE \ 8) = Shape                   ' (also while nobody uses COM: the member may be the first to do it)
    If CrossProc <> 0 And Shape <> 0 Then If ComCall(CrossProc, -1, CROSS_SEND, Shape, Frame, p + CR_CROSS) <> 0 Then SendTo = 1: ErrSet 430, "", "": Exit Function
    ComHome
    MemLongLong(p + CR_PROC) = Proc
    MemLongLong(p + CR_FRAME) = Frame
    MemLongLong(p + CR_NUMBER) = HomeNumber
    MemLongLong(p + CR_SLOT) = Slot
    MemLongLong(p + NO_BLOCK) = ThreadBlock
    MemLongLong(p + NO_UNDER) = mNow
    MemLong(p + NO_THREAD) = SysThreadId()
    If CarryLocked() Then MemLong(p + NO_LOCKED) = 1
    CarryChain p + CR_CHAIN
    If Door = 0 Then MemLong(p + CR_STATUS) = 1
    SysLockEnter mGate
    ' (who gives the object up does it under mGate, and sends back what has come until then: LetGo)
    b = 0
    If MemLongLong(Slot) = Owner Then b = BlockOf(Owner)
    If b <> 0 Then
        MemLongLong(p + CR_TO) = b
        b = b - ThreadBlock
        Do
            last = AtomicAdd(MemLongLong(VarPtr(mCalls) + b), 0)
            MemLongLong(p + CR_NEXT) = last
        Loop Until AtomicCompareExchange(MemLongLong(VarPtr(mCalls) + b), p, last) = last
        If last = NONE Then RingOne b + ThreadBlock
        goes = True
    Else
        goes = False
    End If
    SysLockLeave mGate
    If goes Then
        ' (that one may need this one meanwhile. A ring may be lost: who has not looked at the call for a second is rung again)
        Do Until WaitWhile(p + CR_DONE, 0, 1000, WAIT_CALL, p)
            If AtomicAdd(MemLong(p + CR_STATE), 0) = CALL_NEW Then
                SysLockEnter mGate
                If MemLong(p + CR_STATE) = CALL_NEW Then RingOne MemLongLong(p + CR_TO)
                SysLockLeave mGate
            End If
        Loop
        SendTo = MemLong(p + CR_STATUS)
    Else
        SendTo = BOUNCED
    End If
    k = 0
    If Shape <> 0 And CrossProc <> 0 Then
        If SendTo = BOUNCED Then k = ComCall(CrossProc, -1, CROSS_TAKE, Shape, Frame, p + CR_CROSS)
        k = ComCall(CrossProc, -1, CROSS_HAVE, Shape, Frame, p + CR_CROSS)
    End If
    If SendTo = 1 Then
        ErrClear
        MemCopy ThreadBlock, p + CR_ERR, TB_ERRBYTES
    ElseIf SendTo = 0 And k <> 0 Then
        SendTo = 1
        ErrSet 430, "", ""
    End If
End Function

' ---- forms that are in use here. A form that is unloaded is nobody's, and another thread may load it at once: but not before the library's code that is busy
' with it on this thread's stack has returned.

' The library begins something with the form Root (0: with none that is known yet). Use: 0 To USE_TOP LongLongs on the stack of who calls, which FormUsed gets. A form that an
' event in it belongs to is in use until then too.
Public Sub UseForm(ByVal Use As LongLong, ByVal Root As LongLong)
    If Root <> 0 Then ObjAddRef Root
    MemLongLong(Use + US_NEXT) = mUses
    MemLongLong(Use + US_ROOT) = Root
    MemLongLong(Use + US_ALSO) = 0
    MemLong(Use + US_EVENT) = 0
    mUses = Use
End Sub

' The same round a loop of the program's own: what comes in it is no part of this.
Public Sub UseLoop(ByVal Use As LongLong, ByVal Root As LongLong)
    UseForm Use, Root
    MemLong(Use + US_EVENT) = 1
End Sub

Public Sub FormUsed(ByVal Use As LongLong)
    Dim p As LongLong, n As LongLong
    mUses = MemLongLong(Use + US_NEXT)
    If MemLongLong(Use + US_ROOT) <> 0 Then LetFree MemLongLong(Use + US_ROOT)
    p = MemLongLong(Use + US_ALSO)
    Do While p <> 0
        n = MemLongLong(p)
        LetFree MemLongLong(p + 8)
        MemFree p
        p = n
    Loop
End Sub

Private Sub LetFree(ByVal Root As LongLong)
    Dim kept(0 To 5) As LongLong
    MemCopy VarPtr(kept(0)), ThreadBlock, TB_ERRBYTES                       ' (the member's error is on its way)
    NoError
    CarryFree Root
    ObjRelease Root
    ErrClear
    MemCopy ThreadBlock, VarPtr(kept(0)), TB_ERRBYTES
End Sub

' ---- the one way in: every event that the library starts. The compiler writes these two around the handlers of each RaiseEvent in std-lib and in the program's
' UserControls (CodeGen.GenRaise); SysCom has them for those that come through COM. Use: 0 To EVENT_TOP LongLongs on the stack. Obj: what has the event, 0: nothing that
' can be on a form.
Public Sub EventComes(ByVal Use As LongLong, ByVal Obj As LongLong)
    Dim root As LongLong, p As LongLong, form As Boolean
#If LockCheck Then
    LockFree StrPtr("an event")
#End If
    If Obj <> 0 And HomeNumber <> 0 Then
        root = RootOn(Obj, form)
        If root <> 0 And Not form Then ObjRelease root: root = 0
    End If
    If root <> 0 And mUses <> 0 Then
        ' (the library goes on with it after the event)
        If MemLong(mUses + US_EVENT) = 0 Then
            If Not InUse(root) Then
                p = MemAlloc(16)
                MemLongLong(p) = MemLongLong(mUses + US_ALSO)
                MemLongLong(p + 8) = root
                MemLongLong(mUses + US_ALSO) = p
                ObjAddRef root
            End If
        End If
    End If
    Begins Use, root
    If root <> 0 Then ObjRelease root
End Sub

Public Sub EventGone(ByVal Use As LongLong)
    Dim was As LongLong, k As Long
    If MemLongLong(Use + US_NODE) <> 0 Then NodeEnds Use + US_NODE
    was = Use + US_CHAIN
    If Not SameChain(was, VarPtr(mChain)) Then
        ' (it came through COM: the locks that it took and did not give back are this thread's, and no longer of that chain)
        If HeldLocks <> MemLongLong(Use + US_HELD) Then LocksChain VarPtr(mChain), was, MemLongLong(Use + US_HELD)
        If MemLongLong(was) = 0 And MemLongLong(was + 8) = 0 Then CarryChain was
    End If
    CarryOpen = MemLong(Use + US_OPEN)
    CarryTurn = MemLongLong(Use + US_TURN)
    mTop = MemLongLong(Use + US_WAIT)
    mChain.A = MemLongLong(Use + US_CHAIN): mChain.B = MemLongLong(Use + US_CHAIN + 8)
    FormUsed Use
End Sub

' Code of the program is about to run, in the form Root.
Private Sub Begins(ByVal Use As LongLong, ByVal Root As LongLong)
    Dim w As LongLong, n As LongLong
    UseForm Use, Root
    MemLong(Use + US_EVENT) = 1
    MemLong(Use + US_OPEN) = CarryOpen
    MemLongLong(Use + US_TURN) = CarryTurn
    MemLongLong(Use + US_WAIT) = mTop
    MemLongLong(Use + US_CHAIN) = mChain.A: MemLongLong(Use + US_CHAIN + 8) = mChain.B
    MemLongLong(Use + US_HELD) = HeldLocks
    CarryOpen = 0                                                           ' (what runs now may have loops of its own)
    CarryTurn = 0
    mTop = 0
    CarryChain VarPtr(mChain)
    n = Use + US_NODE
    MemLongLong(n + NO_BLOCK) = 0
    If Root = 0 Or mWords = 0 Then Exit Sub
    ' (the form is shown modally for another thread, which waits for its events)
    w = mWords
    Do While w <> 0
        If MemLongLong(w + WORD_FORM) = Root Then
            MemLongLong(n + NO_BLOCK) = MemLongLong(w + WORD_BLOCK)
            MemLongLong(n + NO_UNDER) = MemLongLong(w + WORD_LEVEL)
            MemLongLong(n + NO_WORD) = w
            MemLong(n + NO_LOCKED) = MemLong(w + WORD_LOCKED)
            MemLong(n + NO_THREAD) = MemLong(w + WORD_THREAD)
            NodeBegins n, False
            Exit Sub
        End If
        w = MemLongLong(w + WORD_NEXT)
    Loop
End Sub

' The work for the node begins on this thread. Apart: it does not get the locks that lie below it.
Private Sub NodeBegins(ByVal Node As LongLong, ByVal Apart As Boolean)
    MemLongLong(Node + NO_OUTER) = mNow
    MemLong(Node + NO_APART) = IIf(Apart, 1, 0)
    If Apart Then CarryApart = CarryApart + 1
    If MemLong(Node + NO_LOCKED) <> 0 Then mInherits = mInherits + 1
    mNow = Node
End Sub

Private Sub NodeEnds(ByVal Node As LongLong)
    mNow = MemLongLong(Node + NO_OUTER)
    If MemLong(Node + NO_APART) <> 0 Then CarryApart = CarryApart - 1
    If MemLong(Node + NO_LOCKED) <> 0 Then mInherits = mInherits - 1
    ' (a Mutex that was not left: the thread has it, and not what it did then)
    If HeldLocks <> 0 Then LocksMove Node, mNow
End Sub

' The form that Obj stands on (or is), counted. Form False: there is none, and it is Obj itself. 0: it is just going.
Private Function RootOn(ByVal Obj As LongLong, ByRef Form As Boolean) As LongLong
    SysLockEnter mGate
    RootOn = RootAt(Obj, Form)
    SysLockLeave mGate
End Function

' (Under mGate.) The same.
Private Function RootAt(ByVal Obj As LongLong, ByRef Form As Boolean) As LongLong
    Dim at As LongLong, up As LongLong
    at = Obj
    Do
        up = MemLongLong(at + OBJ_ON)
        If up = 0 Or up = at Then Exit Do
        at = up
    Loop
    Form = (up <> 0)
    If Not ObjTryAddRef(at) Then
        Form = False
        If at = Obj Then
            at = 0
        ElseIf ObjTryAddRef(Obj) Then
            at = Obj
        Else
            at = 0
        End If
    End If
    RootAt = at
End Function

' (Under mGate.) All of a form gets a number: it is that home's, or nobody's.
Private Sub GiveAll(ByVal Form As LongLong, ByVal Number As LongLong)
    Dim p As LongLong
    p = MemLongLong(Form + OBJ_NEXT)
    Do While p <> 0
        MemLongLong(p + OBJ_HOME) = Number
        p = MemLongLong(p + OBJ_NEXT)
    Loop
End Sub

' A form or a UserControl is made.
Public Sub RootBegins(ByVal Form As LongLong)
    MemLongLong(Form + OBJ_ON) = Form
End Sub

' The UserControl Obj is in that control; 0: no longer.
Public Sub CarryIn(ByVal Obj As LongLong, ByVal Control As LongLong)
    SysLockEnter mGate
    MemLongLong(Obj + OBJ_ON) = Control
    SysLockLeave mGate
End Sub

' A control or control array is on that form (or UserControl) now.
Public Sub CarryOn(ByVal Obj As LongLong, ByVal Form As LongLong, ByVal Number As LongLong)
    SysLockEnter mGate
    If MemLongLong(Obj + OBJ_ON) <> Form Then
        Leaves Obj
        MemLongLong(Obj + OBJ_ON) = Form
        MemLongLong(Obj + OBJ_NEXT) = MemLongLong(Form + OBJ_NEXT)
        MemLongLong(Form + OBJ_NEXT) = Obj
    End If
    MemLongLong(Obj + OBJ_HOME) = Number
    SysLockLeave mGate
End Sub

' It is on no form any more.
Public Sub CarryOff(ByVal Obj As LongLong)
    SysLockEnter mGate
    Leaves Obj
    SysLockLeave mGate
End Sub

Private Sub Leaves(ByVal Obj As LongLong)
    Dim at As LongLong
    at = MemLongLong(Obj + OBJ_ON)
    If at = 0 Then Exit Sub
    at = at + OBJ_NEXT
    Do Until MemLongLong(at) = Obj
        at = MemLongLong(at) + OBJ_NEXT
    Loop
    MemLongLong(at) = MemLongLong(Obj + OBJ_NEXT)
    MemLongLong(Obj + OBJ_ON) = 0: MemLongLong(Obj + OBJ_NEXT) = 0
End Sub

#If LockCheck Then
' (-locks.) A control goes: nothing may lead to it any more.
Public Sub CarryGone(ByVal Obj As LongLong)
    ' (one that is still counted: the program ends, and what is left is told so in any order)
    If MemLongLong(Obj + OBJ_ON) = 0 Or MemLongLong(Obj + 8) > 0 Then Exit Sub
    LocksIn = MemLongLong(Obj + OBJ_ON)
    LockFree StrPtr("the end of a control that its form still counts")
End Sub
#End If

' The form is about to go: what was on it, and somebody still has, is on nothing.
Public Sub RootEnds(ByVal Form As LongLong)
    Dim p As LongLong
    SysLockEnter mGate
    Do
        p = MemLongLong(Form + OBJ_NEXT)
        If p = 0 Then Exit Do
        MemLongLong(Form + OBJ_NEXT) = MemLongLong(p + OBJ_NEXT)
        MemLongLong(p + OBJ_ON) = 0: MemLongLong(p + OBJ_NEXT) = 0
    Loop
    SysLockLeave mGate
End Sub

' It is a form, and in no control.
Public Function IsRoot(ByVal Obj As LongLong) As Boolean
    IsRoot = (MemLongLong(Obj + OBJ_ON) = Obj)
End Function

' The form at Root may have been unloaded: then, if nothing here is busy with it, it is nobody's.
Public Sub CarryFree(ByVal Root As LongLong)
    Dim k As Long
    If MemLongLong(Root + OBJ_HOME) <> HomeNumber Then Exit Sub
    If InUse(Root) Then Exit Sub
    If mWords <> 0 Then GiveWords Root
    If mJobs <> 0 Then If JobHas(Root) Then Exit Sub
    DoorObject = Root
    If ComCall(mDoor, -1, DOOR_LOOSE, 0) = 0 Then Exit Sub
    SysLockEnter mGate
    If IsRoot(Root) Then GiveAll Root, NOBODY
    MemLongLong(Root + OBJ_HOME) = NOBODY
    SysLockLeave mGate
    SendBack
End Sub

' ---- a modal form whose owner belongs to another thread

' On the thread of Form: it waits for Modal, or no longer (0: for none).
Public Sub StopsFor(ByVal Form As LongLong, ByVal Modal As LongLong, ByVal Waits As Boolean)
    If Waits Then
        PairAdd mStops, Form, Modal
    Else
        Do While PairTake(mStops, Form, Modal) <> 0
        Loop
    End If
End Sub

Public Function Stopped(ByVal Form As LongLong) As Boolean
    Dim p As LongLong
    p = mStops
    Do While p <> 0
        If MemLongLong(p + 8) = Form Then Stopped = True: Exit Function
        p = MemLongLong(p)
    Loop
End Function

' On the thread of Modal: Form waits for it. 0: it does so no more; the result is the form that did, with the reference.
Public Function ModalStops(ByVal Modal As LongLong, ByVal Form As LongLong) As LongLong
    If Form = 0 Then ModalStops = PairTake(mStopsOf, Modal, 0): Exit Function
    ObjAddRef Form
    PairAdd mStopsOf, Modal, Form
End Function

Private Sub PairAdd(First As LongLong, ByVal A As LongLong, ByVal B As LongLong)
    Dim p As LongLong
    p = MemAlloc(24)
    MemLongLong(p) = First
    MemLongLong(p + 8) = A
    MemLongLong(p + 16) = B
    First = p
End Sub

' Takes a pair of A out, the one with B or (0) any, and tells its B.
Private Function PairTake(First As LongLong, ByVal A As LongLong, ByVal B As LongLong) As LongLong
    Dim p As LongLong, before As LongLong
    p = First
    Do While p <> 0
        If MemLongLong(p + 8) = A Then If B = 0 Or MemLongLong(p + 16) = B Then Exit Do
        before = p
        p = MemLongLong(p)
    Loop
    If p = 0 Then Exit Function
    PairTake = MemLongLong(p + 16)
    If before = 0 Then First = MemLongLong(p) Else MemLongLong(before) = MemLongLong(p)
    MemFree p
End Function

' ---- documents of a printer. From the first output to EndDoc or KillDoc it is the printer of one thread; what others want of it waits until then.

Public Sub JobOpened(ByVal Obj As LongLong)
    Dim b As LongLong
    b = MemAlloc(16)
    MemLongLong(b) = mJobs
    MemLongLong(b + 8) = Obj
    mJobs = b
End Sub

Public Sub JobClosed(ByVal Obj As LongLong)
    Dim b As LongLong, before As LongLong
    b = mJobs
    Do While b <> 0
        If MemLongLong(b + 8) = Obj Then Exit Do
        before = b
        b = MemLongLong(b)
    Loop
    If b = 0 Then Exit Sub
    If before = 0 Then mJobs = MemLongLong(b) Else MemLongLong(before) = MemLongLong(b)
    MemFree b
    CarryFree Obj
    If CarryPending() Then RingMe                                           ' (what others want of a printer waited for this)
End Sub

Private Function JobHas(ByVal Obj As LongLong) As Boolean
    Dim b As LongLong
    b = mJobs
    Do While b <> 0
        If MemLongLong(b + 8) = Obj Then JobHas = True: Exit Function
        b = MemLongLong(b)
    Loop
End Function

' The program ends, and with it a document that another thread has begun.
Public Sub JobTaken(ByVal Obj As LongLong)
    SysLockEnter mGate
    MemLongLong(Obj + OBJ_HOME) = HomeNumber
    SysLockLeave mGate
End Sub

' Who waits for the work of Node, or for that one, is this thread: it cannot end its document before.
Private Function ForMe(ByVal Node As LongLong) As Boolean
    Dim q As LongLong
    If MemLongLong(Node + NO_BLOCK) = ThreadBlock Then ForMe = True: Exit Function
    q = MemLongLong(Node + NO_UNDER)
    Do While q <> 0
        If ForMe(q) Then ForMe = True: Exit Function
        If MemLong(q + NO_APART) <> 0 Then Exit Do
        q = MemLongLong(q + NO_OUTER)
    Loop
End Function

' Code of the library on this thread's stack is busy with the form.
Private Function InUse(ByVal Root As LongLong) As Boolean
    Dim u As LongLong, p As LongLong
    u = mUses
    Do While u <> 0
        If MemLongLong(u + US_ROOT) = Root Then InUse = True: Exit Function
        p = MemLongLong(u + US_ALSO)
        Do While p <> 0
            If MemLongLong(p + 8) = Root Then InUse = True: Exit Function
            p = MemLongLong(p)
        Loop
        u = MemLongLong(u + US_NEXT)
    Loop
End Function

' ---- forms that are shown modally for other threads

Public Sub WordAsked(ByVal Word As LongLong, ByVal Form As LongLong, ByVal Block As LongLong, ByVal Level As LongLong)
    MemLongLong(Word + WORD_NEXT) = mWords
    MemLongLong(Word + WORD_FORM) = Form
    MemLongLong(Word + WORD_GIVEN) = 0
    MemLongLong(Word + WORD_BLOCK) = Block
    MemLongLong(Word + WORD_LEVEL) = Level
    MemLongLong(Word + WORD_TO) = ThreadBlock
    ' (this runs in a call of that thread)
    MemLong(Word + WORD_LOCKED) = MemLong(mNow + NO_LOCKED)
    MemLong(Word + WORD_THREAD) = MemLong(mNow + NO_THREAD)
    mWords = Word
End Sub

Public Sub WordGone(ByVal Word As LongLong)
    Dim w As LongLong
    If mWords = Word Then mWords = MemLongLong(Word + WORD_NEXT): Exit Sub
    w = mWords
    Do While w <> 0
        If MemLongLong(w + WORD_NEXT) = Word Then MemLongLong(w + WORD_NEXT) = MemLongLong(Word + WORD_NEXT): Exit Sub
        w = MemLongLong(w + WORD_NEXT)
    Loop
End Sub

' The form is closed or hidden. Who waits for that goes on when the event is over in which it was (as Show on the form's own thread does).
Public Sub WordDue(ByVal Form As LongLong)
    Dim w As LongLong
    w = mWords
    Do While w <> 0
        If MemLongLong(w + WORD_FORM) = Form Then MemLong(w + WORD_DUE) = 1
        w = MemLongLong(w + WORD_NEXT)
    Loop
    If mWords <> 0 Then If Not InUse(Form) Then GiveWords Form
End Sub

Private Sub GiveWords(ByVal Form As LongLong)
    Dim w As LongLong, n As LongLong, k As Long
    w = mWords
    Do While w <> 0
        n = MemLongLong(w + WORD_NEXT)
        If MemLongLong(w + WORD_FORM) = Form And MemLong(w + WORD_DUE) <> 0 Then
            WordGone w
            k = AtomicExchange(MemLong(w + WORD_GIVEN), 1)                   ' (after this it may be gone)
            WakeAll w + WORD_GIVEN
        End If
        w = n
    Loop
End Sub

' The calls that wait for what is no longer this thread's go back to who sent them.
Private Sub SendBack()
    Dim p As LongLong, n As LongLong, last As LongLong
    If AtomicAdd(mCalls, 0) = NONE And mWaiting = 0 Then Exit Sub
    SeeCalls
    p = mWaiting
    Do While p <> 0
        n = MemLongLong(p + CR_NEXT)
        If MemLongLong(MemLongLong(p + CR_SLOT)) <> HomeNumber Then
            If last = 0 Then mWaiting = n Else MemLongLong(last + CR_NEXT) = n
            Done p, BOUNCED
        Else
            last = p
        End If
        p = n
    Loop
    If CarryPending() Then RingMe                                           ' (SeeCalls took their ring)
End Sub

' ---------------------------------------------------------------- the home does what others ask

Private Sub Done(ByVal P As LongLong, ByVal Status As Long)
    Dim k As Long, n As LongLong
    StateOf P, CALL_BEGUN
    n = MemLongLong(P + CR_NUMBER)
    MemLong(P + CR_STATUS) = Status
    ' (after this P may be gone; the wake uses only its address)
    k = AtomicExchange(MemLong(P + CR_DONE), 1)
    SysWakeAll P + CR_DONE
    If n <> 0 Then
        SysLockEnter mGate
        n = BlockOf(n)
        If n <> 0 Then RingOne n
        SysLockLeave mGate
    End If
End Sub

' The program ends: the forms of this thread are unloaded. (As in DoCall: it may be in the middle of a wait.)
Private Sub HereEnds()
    Dim u(0 To EVENT_TOP) As LongLong, kept(0 To 5) As LongLong, top As LongLong, k As Long
    mOver = 1
    OverStep
    top = mTop
    If top <> 0 Then k = AtomicExchange(MemLong(top + WA_BUSY), 1)
    MemCopy VarPtr(kept(0)), ThreadBlock, TB_ERRBYTES
    NoError
    Begins VarPtr(u(0)), 0
    k = ComCall(mOverProc, -1, 0)
    EventGone VarPtr(u(0))
    ErrClear
    MemCopy ThreadBlock, VarPtr(kept(0)), TB_ERRBYTES
    If top <> 0 Then k = AtomicExchange(MemLong(top + WA_BUSY), 0)
    mOver = 2
    OverStep
    If OthersUnload(True) <> 2 Then k = ComCall(mOverProc, -1, 1)
End Sub

' The home Number is to look at its records (BeforeCall) as soon as it takes calls. Nobody waits for that.
Public Sub CarryLook(ByVal Number As LongLong)
    Dim b As LongLong, k As Long
    SysLockEnter mGate
    b = BlockOf(Number)
    If b <> 0 Then
        k = AtomicExchange(MemLong(VarPtr(mLook) + b - ThreadBlock), 1)
        If k = 0 Then RingOne b
    End If
    SysLockLeave mGate
End Sub

' (It has events of the program, so locks hold it up as they do with a call: MayDo.)
Private Function MayLook() As Boolean
    If AtomicAdd(mLook, 0) = 0 Or BeforeCall = 0 Then Exit Function
    If CarryOpen = 0 Then If mAlone <> 0 Then Exit Function Else If CarryLocked() Then Exit Function
    MayLook = True
End Function

Private Sub LookNow()
    Dim u(0 To EVENT_TOP) As LongLong, kept(0 To 5) As LongLong, top As LongLong, k As Long
    k = AtomicExchange(mLook, 0)
    top = mTop
    If top <> 0 Then k = AtomicExchange(MemLong(top + WA_BUSY), 1)
    MemCopy VarPtr(kept(0)), ThreadBlock, TB_ERRBYTES
    NoError
    Begins VarPtr(u(0)), 0
    k = ComCall(BeforeCall, -1)
    EventGone VarPtr(u(0))
    ErrClear
    MemCopy ThreadBlock, VarPtr(kept(0)), TB_ERRBYTES
    If top <> 0 Then k = AtomicExchange(MemLong(top + WA_BUSY), 0)
End Sub

' Does what other threads wait for, as far as the locks of this one let it. It may be called in the middle of such a call, by the loop of a modal form for example.
' Those that come meanwhile ring again: threads that call without a pause do not keep the home here.
Public Sub CarryServe()
    Dim p As LongLong, n As Long, was As LongLong, apart As Boolean
    If HomeNumber = 0 Then Exit Sub
    If mOverProc <> 0 And mOver = 0 Then HereEnds
    If MayLook() Then LookNow
    If AtomicAdd(mCalls, 0) = NONE And mWaiting = 0 Then Exit Sub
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
        p = NextCall(apart)
        If p = 0 Then Exit Do
        If CarryPending() Then RingMe                                       ' (this one may run a loop of its own)
        DoCall p, apart
    Loop
    CarryTurn = was
    If CarryPending() Then RingMe
End Sub

' ---- what a home does of it. Without a lock: everything. With one, or when it works for somebody who has one, only what its own wait needs, and what
' cannot run code of the program.

' The oldest call that may be done now, taken out; 0: none. Apart: see NO_APART.
Private Function NextCall(ByRef Apart As Boolean) As LongLong
    Dim p As LongLong, last As LongLong, held As Boolean
    Apart = False
    p = mWaiting
    Do While p <> 0
        If MayDo(p) Then
            If last = 0 Then mWaiting = MemLongLong(p + CR_NEXT) Else MemLongLong(last + CR_NEXT) = MemLongLong(p + CR_NEXT)
            NextCall = p
            Exit Function
        End If
        If MemLong(p + CR_STATE) = CALL_HELD Then held = True
        last = p
        p = MemLongLong(p + CR_NEXT)
    Loop
    If Not held Then Exit Function
    ' (each waits for the next one, and the last one for this thread: one of them must go on. Who takes it does not wait any more, so no other one sees the circle)
    SysLockEnter mGate
    p = Circle(True)
    If p <> 0 And mTop <> 0 Then MemLong(mTop + WA_BUSY) = 1
    SysLockLeave mGate
    If p = 0 Then Exit Function
    If mWaiting = p Then
        mWaiting = MemLongLong(p + CR_NEXT)
    Else
        last = mWaiting
        Do Until MemLongLong(last + CR_NEXT) = p
            last = MemLongLong(last + CR_NEXT)
        Loop
        MemLongLong(last + CR_NEXT) = MemLongLong(p + CR_NEXT)
    End If
    Apart = True
    NextCall = p
End Function

' Something waits that this home can do now.
Public Function CarryPending() As Boolean
    Dim p As LongLong
    If HomeNumber = 0 Then Exit Function
    If MayLook() Then CarryPending = True: Exit Function
    If AtomicAdd(mCalls, 0) <> NONE Or (mOverProc <> 0 And mOver = 0) Then CarryPending = True: Exit Function
    p = mWaiting
    Do While p <> 0
        If MayDo(p) Then CarryPending = True: Exit Function
        p = MemLongLong(p + CR_NEXT)
    Loop
End Function

Private Function MayDo(ByVal P As LongLong) As Boolean
    ' (not its end: who would end the document after that?)
    If mJobs <> 0 And MemLong(P + CR_STATUS) = 0 Then
        If JobHas(MemLongLong(MemLongLong(P + CR_FRAME))) Then If Not ForMe(P) Then StateOf P, CALL_PAPER: Exit Function
    End If
    MayDo = True
    If mAlone = 0 Then If Not CarryLocked() Then Exit Function
    If CarryOpen <> 0 Then Exit Function
    If MemLongLong(MemLongLong(P + CR_SLOT)) <> HomeNumber Then Exit Function                 ' (it only goes back)
    If MemLongLong(MemLongLong(P + CR_FRAME)) = 0 Then Exit Function                          ' (AskHomes: the program is to end, and no lock holds up that)
    If mInBox <> 0 Then Exit Function                                                         ' (its code does not go on, and so the lock that it works for is not given back)
    If mTop <> 0 Then If Behalf(P, MemLong(mTop + WA_KIND), MemLongLong(mTop + WA_TARGET)) Then Exit Function
    If MemLongLong(P + CR_CHAIN) <> 0 Then If SameChain(P + CR_CHAIN, VarPtr(mChain)) Then Exit Function
    StateOf P, CALL_HELD
    MayDo = False
End Function

Private Sub StateOf(ByVal P As LongLong, ByVal State As Long)
    Dim was As Long
    was = AtomicExchange(MemLong(P + CR_STATE), State)
    If was = State Then Exit Sub
    If was = CALL_HELD Then was = AtomicAdd(mHeldCount, -1)
    If State = CALL_HELD Then was = AtomicAdd(mHeldCount, 1)
End Sub

' The work of Node is for what this thread waits for.
Private Function Behalf(ByVal Node As LongLong, ByVal Kind As Long, ByVal Target As LongLong) As Boolean
    Dim u As LongLong
    Behalf = True
    u = MemLongLong(Node + NO_UNDER)
    Select Case Kind
    Case WAIT_CALL: If Node = Target Then Exit Function
    Case WAIT_WORD: If MemLongLong(Node + NO_WORD) = Target Then Exit Function
    Case WAIT_THREAD: If MemLong(Node + NO_THREAD) = Target And u = 0 Then Exit Function
    End Select
    Do While u <> 0
        If Behalf(u, Kind, Target) Then Exit Function
        If MemLong(u + NO_APART) <> 0 Then Exit Do
        u = MemLongLong(u + NO_OUTER)
    Loop
    Behalf = False
End Function

Private Function SameChain(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    SameChain = MemLongLong(A) = MemLongLong(B) And MemLongLong(A + 8) = MemLongLong(B + 8) And (MemLongLong(A) <> 0 Or MemLongLong(A + 8) <> 0)
End Function

' (Under mGate.) Each thread that waits does so for one other one. From this thread along these, until it comes back to this one: the result is the call that the circle
' comes back by, when it is held back here. Mine False: not that one counts, but each home on the way is rung whose call is held back and that closes the circle.
' 0: there is no circle, or nothing held back in it can end it (then the program's own locks are the circle).
Private Function Circle(ByVal Mine As Boolean) As LongLong
    Dim w As LongLong, c As LongLong, b As LongLong, n As Long, ring As LongLong
    w = mTop
    If w = 0 Then w = WaitInChain(VarPtr(mChain), ThreadBlock)
    Do While w <> 0
        n = n + 1
        If n > 100000 Then Exit Do
        If Not StepOn(w, b, c) Then Exit Do
        If c <> 0 And ring = 0 Then ring = b
        If b = ThreadBlock Then
            If Mine Then Circle = c Else If ring <> 0 Then RingOne ring
            Exit Do
        End If
    Loop
End Function

' (Under mGate.) From the wait W to what the one waits for that it waits for: Block is that thread's (0: it has no windows), Held the call when that is what holds
' it back. False: that one goes on by itself, or nobody knows who it is.
Private Function StepOn(ByRef W As LongLong, ByRef Block As LongLong, ByRef Held As LongLong) As Boolean
    Dim b As LongLong, k As Long, t As LongLong, id As Long
    t = MemLongLong(W + WA_TARGET)
    Held = 0
    Select Case MemLong(W + WA_KIND)
    Case WAIT_CALL
        k = AtomicAdd(MemLong(t + CR_STATE), 0)
        If k < CALL_HELD Or AtomicAdd(MemLong(t + CR_DONE), 0) <> 0 Then Exit Function     ' (its home does it at once, or as soon as it has time)
        b = MemLongLong(t + CR_TO)
        If k = CALL_HELD Then Held = t
    Case WAIT_WORD
        If AtomicAdd(MemLong(t + WORD_GIVEN), 0) <> 0 Then Exit Function
        b = MemLongLong(t + WORD_TO)
    Case WAIT_THREAD: id = t
    Case WAIT_LOCK: id = AtomicAdd(MemLong(t), 0): If id = 0 Then Exit Function
    Case Else: Exit Function
    End Select
    k = MemLong(W + WA_KIND)
    W = mWaits
    Do While W <> 0
        If b <> 0 Then
            If MemLongLong(W + WA_BLOCK) = b Then Exit Do
        ElseIf k = WAIT_THREAD Then
            If MemLong(W + WA_THREAD) = id Then Exit Do
        Else
            If MemLong(MemLongLong(W + WA_BLOCK) + TB_LOCKER) = id Then Exit Do
        End If
        W = MemLongLong(W + WA_NEXT)
    Loop
    If W <> 0 Then b = MemLongLong(W + WA_BLOCK) Else If b = 0 Then b = HomeBy(k, id)
    If W <> 0 Then If AtomicAdd(MemLong(W + WA_BUSY), 0) <> 0 Then W = 0
    ' (it does not wait here; but it may wait in a call of COM for a thread that does)
    If W = 0 And b <> 0 Then W = WaitInChain(VarPtr(mChain) + b - ThreadBlock, b)
    Block = b
    StepOn = True
End Function

' (Under mGate.) The block of the home whose thread has the system's number Id, or (WAIT_LOCK) that number as an owner of locks; 0: none.
Private Function HomeBy(ByVal Kind As Long, ByVal Id As Long) As LongLong
    Dim i As Long, at As LongLong
    If Kind = WAIT_LOCK Then at = TB_LOCKER Else at = VarPtr(mThread) - ThreadBlock
    For i = 0 To mHomeCount - 1
        If MemLong(mHomeBlock(i) + at) = Id Then HomeBy = mHomeBlock(i): Exit Function
    Next
End Function

' (Under mGate.) What a thread waits for to which COM brought a call from that chain, and which is not the one with Block; 0: none.
Private Function WaitInChain(ByVal Chain As LongLong, ByVal Block As LongLong) As LongLong
    Dim w As LongLong
    If MemLongLong(Chain) = 0 And MemLongLong(Chain + 8) = 0 Then Exit Function
    w = mWaits
    Do While w <> 0
        If MemLongLong(w + WA_BLOCK) <> Block Then If MemLong(w + WA_BUSY) = 0 Then If SameChain(w + WA_CHAIN, Chain) Then WaitInChain = w: Exit Function
        w = MemLongLong(w + WA_NEXT)
    Loop
End Function

' This thread has a lock, or does something for a thread that has one: events of others are not for now.
Public Function CarryLocked() As Boolean
    If mInherits > 0 Then CarryLocked = True: Exit Function
    If HeldLocks <> 0 Then CarryLocked = LocksHere()
End Function

' The home does something that takes messages on its way, and calls of others are to find it done: they wait meanwhile, as if it had a lock. Returns what CarryAgain gets.
Public Function CarryAlone() As Long
    CarryAlone = CarryOpen
    CarryOpen = 0
    mAlone = mAlone + 1
End Function

Public Sub CarryAgain(ByVal Was As Long)
    CarryOpen = Was
    mAlone = mAlone - 1
    If mAlone = 0 Then CarryUnlocked
End Sub

' The last lock was given back.
Public Sub CarryUnlocked()
    Dim k As Long
    If HomeNumber = 0 Then Exit Sub
    If CarryLocked() Then Exit Sub
    If CarryPending() Then RingMe
    If mPaintLate <> 0 Then
        mPaintLate = 0
        k = ComCall(mDoor, -1, DOOR_PAINT, 0)
    End If
End Sub

' A Paint event of the program is not for now: this thread waits in the middle of a lock. It comes when the lock is given back (DOOR_PAINT).
Public Function PaintWaits() As Boolean
    If mTop = 0 Then Exit Function
    PaintWaits = CarryLocked()
    If PaintWaits Then mPaintLate = 1
End Function

' DoEvents where other threads use the windows: 10 milliseconds for them, then it goes on with the program.
Public Sub CarryEvents()
    Dim was As LongLong, opened As Long
    If HomeNumber = 0 Then SysDoEvents: Exit Sub
    was = CarryTurn
    CarryTurn = SysMilliseconds() + 10
    SysDoEvents
    CarryTurn = was
    opened = CarryOpen
    CarryOpen = 1
    CarryServe
    CarryOpen = opened
End Sub

Private Sub DoCall(ByVal P As LongLong, ByVal Apart As Boolean)
    Dim status As Long, kept(0 To 5) As LongLong, k As Long, u(0 To EVENT_TOP) As LongLong, root As LongLong, form As Boolean, top As LongLong
#If DebugBuild Then
    Dim debugged(0 To 3) As LongLong
#End If
    If MemLongLong(MemLongLong(P + CR_SLOT)) <> HomeNumber Then Done P, BOUNCED: Exit Sub
    StateOf P, CALL_BEGUN
    top = mTop
    If top <> 0 Then k = AtomicExchange(MemLong(top + WA_BUSY), 1)
#If DebugBuild Then
    DebugLend MemLongLong(P + NO_BLOCK), MemLong(P + NO_THREAD), VarPtr(debugged(0))
#End If
    MemCopy VarPtr(kept(0)), ThreadBlock, TB_ERRBYTES                       ' (an error of what the home does itself now stays as it is)
    NoError
    If MemLongLong(MemLongLong(P + CR_FRAME)) <> 0 Then root = RootOn(MemLongLong(MemLongLong(P + CR_FRAME)), form)
    NodeBegins P, Apart
    Begins VarPtr(u(0)), root
    If root <> 0 Then ObjRelease root
    k = 0
    If MemLongLong(P + CR_SHAPE) <> 0 And CrossProc <> 0 Then k = ComCall(CrossProc, -1, CROSS_TAKE, MemLongLong(P + CR_SHAPE), MemLongLong(P + CR_FRAME), P + CR_CROSS)
    If k = 0 Then
        If BeforeCall <> 0 Then k = ComCall(BeforeCall, -1)
        status = ComCall(MemLongLong(P + CR_PROC), -1, ThreadBlock, MemLongLong(P + CR_FRAME))
    Else
        status = 1
        ErrSet 430, "", ""
    End If
    If MemLongLong(P + CR_SHAPE) <> 0 And CrossProc <> 0 Then
        k = ComCall(CrossProc, -1, IIf(status = 0, CROSS_RETURN, CROSS_BACK), MemLongLong(P + CR_SHAPE), MemLongLong(P + CR_FRAME), P + CR_CROSS)
        If k <> 0 And status = 0 Then status = 1: ErrSet 430, "", ""
    End If
    If status = 1 Then
        MemCopy P + CR_ERR, ThreadBlock, TB_ERRBYTES
        NoError
    Else
        ErrClear
    End If
    EventGone VarPtr(u(0))
    NodeEnds P
    MemCopy ThreadBlock, VarPtr(kept(0)), TB_ERRBYTES
#If DebugBuild Then
    DebugTakeBack VarPtr(debugged(0))
#End If
    Done P, status
    If top <> 0 Then k = AtomicExchange(MemLong(top + WA_BUSY), 0)
End Sub

#If DebugBuild Then
' The program is stopped, and so is this home: it does only what the debugger wants to know through another thread.
Public Sub CarryForDebugger()
    Dim p As LongLong, last As LongLong
    If HomeNumber = 0 Then Exit Sub
    SeeCalls
    p = mWaiting
    Do While p <> 0
        If DebugAsks(MemLongLong(p + NO_BLOCK)) Then Exit Do
        last = p
        p = MemLongLong(p + CR_NEXT)
    Loop
    If p <> 0 Then
        If last = 0 Then mWaiting = MemLongLong(p + CR_NEXT) Else MemLongLong(last + CR_NEXT) = MemLongLong(p + CR_NEXT)
        DoCall p, False
        If CarryPending() Then RingMe                   ' (a loop of the call's own may have used up the ring of one that still waits; without a call done, none is used up)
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
        StateOf p, CALL_SEEN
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

' ---------------------------------------------------------------- waiting: here, and only here

' Waits while the Long at Address is Value; Milliseconds -1: as long as it takes, True when it changed. A home draws its windows and does what others ask meanwhile.
' Clicks, keys and timers stay in the queue (owner's choice; with DOOR_NEXT they would come through).
' A thread that uses COM is a home too: its objects are called by others while it waits.
' Kind and Target (WAIT_): whom it waits for, so that a circle can be seen. Threads without forms say so too: they may be in the middle of one.
Public Function WaitWhile(ByVal Address As LongLong, ByVal Value As Long, ByVal Milliseconds As Long, ByVal Kind As Long, ByVal Target As LongLong) As Boolean
    Dim last As LongLong, remain As Long, k As Long, was As LongLong, w(0 To WA_TOP) As LongLong, before As LongLong, p As LongLong, opened As Long
#If LockCheck Then
    LockFree StrPtr("a wait")
#End If
    ComHome
    before = mTop
    p = VarPtr(w(0))
    MemLongLong(p + WA_BLOCK) = ThreadBlock
    MemLongLong(p + WA_TARGET) = Target
    MemLong(p + WA_KIND) = Kind
    MemLong(p + WA_THREAD) = SysThreadId()
    CarryChain p + WA_CHAIN
    SysLockEnter mGate
    MemLongLong(p + WA_NEXT) = mWaits
    mWaits = p
    SysLockLeave mGate
    mTop = p
    If HomeNumber = 0 Then
        LookRound
        WaitWhile = SysWaitWhile(Address, Value, Milliseconds)
        WaitOver p
        mTop = before
        Exit Function
    End If
    ' (a procedure of the program that the system called, in a loop of the program, may wait too)
    opened = CarryOpen
    CarryOpen = 0
    remain = -1
    If Milliseconds > 0 Then last = SysMilliseconds() + Milliseconds
    was = AtomicExchange(mAwaits, Address)
    k = AtomicAdd(mEnlisted, 1)
    Do
        If AtomicAdd(MemLong(Address), 0) <> Value Then WaitWhile = True: Exit Do
        CarryServe
        ' (what was served may have waited itself, and who wakes that one does not ring for this one)
        If AtomicAdd(MemLong(Address), 0) <> Value Then WaitWhile = True: Exit Do
        If Milliseconds >= 0 Then
            If Milliseconds > 0 Then remain = last - SysMilliseconds()
            If Milliseconds = 0 Or remain <= 0 Then Exit Do
        End If
        LookRound
        k = ComCall(mDoor, -1, DOOR_WAIT, remain)
    Loop
    k = AtomicAdd(mEnlisted, -1)
    was = AtomicExchange(mAwaits, was)
    WaitOver p
    mTop = before
    CarryOpen = opened
    ' (the ring of a call that came just now may have ended this wait)
    If CarryPending() Then RingMe
End Function

' (Another thread may be reading it)
Private Sub WaitOver(ByVal W As LongLong)
    Dim p As LongLong
    SysLockEnter mGate
    If mWaits = W Then
        mWaits = MemLongLong(W + WA_NEXT)
    Else
        p = mWaits
        Do Until MemLongLong(p + WA_NEXT) = W
            p = MemLongLong(p + WA_NEXT)
        Loop
        MemLongLong(p + WA_NEXT) = MemLongLong(W + WA_NEXT)
    End If
    SysLockLeave mGate
End Sub

' This thread is about to sleep: if that closes a circle with a call that another home holds back, that home looks again.
Private Sub LookRound()
    Dim p As LongLong
    If AtomicAdd(mHeldCount, 0) = 0 Then Exit Sub
    SysLockEnter mGate
    p = Circle(False)
    SysLockLeave mGate
End Sub

Private Sub ComHome()
    Dim n As LongLong
    If HomeNumber <> 0 Or CrossProc = 0 Then Exit Sub
    If mAnyDoor = 0 Then
        ' (no thread has windows. Only the first one is one that COM's calls wait for)
        If MemLong(ThreadBlock + TB_COM) = 3 Then n = CarryOwner(ComDoor)
    ElseIf (MemLong(ThreadBlock + TB_COM) And 1) <> 0 Then
        n = CarryOwner(mAnyDoor)
    End If
End Sub

' The Long at Address has changed: who waits for that looks again, all of them or one of those that have no windows, and all that have.
Public Sub WakeAll(ByVal Address As LongLong)
    SysWakeAll Address
    WakeHomes Address
End Sub

Public Sub WakeOne(ByVal Address As LongLong)
    SysWakeOne Address
    WakeHomes Address
End Sub

Private Sub WakeHomes(ByVal Address As LongLong)
    Dim i As Long
    If AtomicAdd(mEnlisted, 0) = 0 Then Exit Sub
    SysLockEnter mGate
    For i = 0 To mHomeCount - 1
        If AtomicAdd(MemLongLong(VarPtr(mAwaits) + mHomeBlock(i) - ThreadBlock), 0) = Address Then RingOne mHomeBlock(i)
    Next
    SysLockLeave mGate
End Sub

' ---------------------------------------------------------------- locks

' The call that this thread is in the middle of, for the record of a lock that it takes (ObjectLocks).
Public Function CarryLevel() As LongLong
    CarryLevel = mNow
End Function

' The lock that thread Number has taken, while it was in the middle of the node Level, is for what runs here now: that is part of the same work, or of what that
' waits for. Chain: where the record of the lock has what CarryChain wrote.
Public Function CarryLent(ByVal Number As Long, ByVal Level As LongLong, ByVal Chain As LongLong) As Boolean
    Dim c(0 To 1) As LongLong
    If Number = 0 Then Exit Function
    If Waits(ThreadBlock, mNow, Number, Level) Then CarryLent = True: Exit Function
    ' (or its thread waits for a call of COM's, to a control of another thread for instance, which ended up here)
    If MemLong(ThreadBlock + TB_LOCKER) = Number Or MemLongLong(Chain) = 0 Then Exit Function
    CarryChain VarPtr(c(0))
    CarryLent = SameChain(VarPtr(c(0)), Chain)
End Function

' This thread has just begun to use COM.
Public Sub CarryCom()
    CarryChain VarPtr(mChain)
End Sub

' For the record of a lock that this thread takes: COM's own number for the chain of calls that it is in, the same on all threads which the chain has come to;
' 0 without COM.
Public Sub CarryChain(ByVal Chain As LongLong)
    Dim k As Long
    MemLongLong(Chain) = 0: MemLongLong(Chain + 8) = 0
    If CrossProc <> 0 Then If (MemLong(ThreadBlock + TB_COM) And 1) <> 0 Then k = ComCall(CrossProc, -1, CROSS_CHAIN, 0, Chain, 0)
End Sub

' The thread with that block, in the middle of the node Under, is thread Number and has the lock from there or from before, or it works for one of which that holds.
Private Function Waits(ByVal Block As LongLong, ByVal Under As LongLong, ByVal Number As Long, ByVal Level As LongLong) As Boolean
    Dim q As LongLong, own As Boolean
    own = (MemLong(Block + TB_LOCKER) = Number)
    q = Under
    Do
        ' (what that thread took in a node which it does while it waits is no business of this one)
        If own And q = Level Then Waits = True: Exit Function
        If q = 0 Then Exit Function
        If Waits(MemLongLong(q + NO_BLOCK), MemLongLong(q + NO_UNDER), Number, Level) Then Waits = True: Exit Function
        If MemLong(q + NO_APART) <> 0 Then Exit Function
        q = MemLongLong(q + NO_OUTER)
    Loop
End Function

' ---------------------------------------------------------------- the end

' The system has told this thread that the program ends. The forms of every thread are unloaded now, each by its own thread and all at the same time: one may need what another
' one only gives back when its form is closed. Proc is called on each of them (0), and where the last one is done (1). It returns when that is done, or when the others wait for
' what this thread does after it.
Public Sub CarryEnds(ByVal Proc As LongLong)
    Dim k As Long
    If mOver = 1 Then Exit Sub
    If HomeNumber = 0 Then
        ' (this thread is at its own end: its home and its forms are gone, and its hidden window, which the system tells of the end too, not yet. What is done here tells that
        ' window once more)
        If mOver <> 0 Then Exit Sub
        mOver = 1
        k = ComCall(Proc, -1, 0)
        mOver = 2
        Exit Sub
    End If
    If mOver = 0 Then
        If AtomicCompareExchange(mOverProc, Proc, 0) = 0 Then TellHomes DOOR_RING
        HereEnds
    End If
    OthersEnd
End Sub

' This thread has unloaded its forms because the program ends, or is at it.
Public Function CarryEnding() As Boolean
    CarryEnding = (mOver <> 0)
End Function

' Another thread is still at it.
Public Function CarryAtEnd() As Boolean
    CarryAtEnd = (OthersUnload(True) = 2)
End Function

' One of its forms is in Unload (1) or no longer (-1).
Public Sub CarryLeaves(ByVal By As Long)
    mInUnload = mInUnload + By
    If By < 0 Then OverStep
End Sub

Private Sub OverStep()
    If AtomicAdd(mOverSteps, 1) <> 0 Then WakeAll VarPtr(mOverSteps)
End Sub

' A box was closed because the program ends, and so this thread does not go on with the code that asked (Runtime.BoxOver). The process does not end before the forms
' of all other threads are unloaded.
Public Sub CarryOver()
    ' (what the code had may be what an Unload waits for)
    JobsOver
    LocksOver
    mInBox = 1
    OverStep
    OthersEnd
End Sub

' Until the other threads have unloaded their forms. When none of them does anything for OVER_WAIT while one has not heard of the end, that one computes: it is not waited for.
Private Sub OthersEnd()
    Dim n As Long, k As Long, since As LongLong
    since = SysMilliseconds()
    Do
        n = AtomicAdd(mOverSteps, 0)
        k = OthersUnload(False)
        If k = 0 Then Exit Do
        If k = 2 Then since = SysMilliseconds() Else If SysMilliseconds() - since > OVER_WAIT Then Exit Do
        ' (one that begins to wait for this thread takes no step)
        If WaitWhile(VarPtr(mOverSteps), n, 200, WAIT_OTHER, 0) Then since = SysMilliseconds()
    Loop
End Sub

' 0: no home has a form to unload any more; 1: one has not heard of the end; 2: one is at it. An Unload in which a box was open before does not go on, and one that waits
' for this thread not now: All counts that one too.
Private Function OthersUnload(ByVal All As Boolean) As Long
    Dim i As Long, b As LongLong, s As Long, k As Long
    SysLockEnter mGate
    For i = 0 To mHomeCount - 1
        b = mHomeBlock(i) - ThreadBlock
        If b <> 0 Then
            s = AtomicAdd(MemLong(VarPtr(mOver) + b), 0)
            If s < 2 Or (AtomicAdd(MemLong(VarPtr(mInUnload) + b), 0) > 0 And AtomicAdd(MemLong(VarPtr(mInBox) + b), 0) = 0) Then
                If All Then k = 0 Else k = IIf(WaitsForMe(mHomeBlock(i)), 1, 0)
                If k = 0 Then OthersUnload = IIf(s = 0, 1, 2): If s <> 0 Then Exit For
            End If
        End If
    Next
    SysLockLeave mGate
End Function

' (Under mGate.) The thread with that block waits for something that this one does not give any more.
Private Function WaitsForMe(ByVal Block As LongLong) As Boolean
    Dim w As LongLong, b As LongLong, c As LongLong, n As Long
    w = mWaits
    Do While w <> 0
        If MemLongLong(w + WA_BLOCK) = Block Then Exit Do
        w = MemLongLong(w + WA_NEXT)
    Loop
    If w <> 0 Then If AtomicAdd(MemLong(w + WA_BUSY), 0) <> 0 Then Exit Function
    Do While w <> 0 And n < 100000
        n = n + 1
        If Not StepOn(w, b, c) Then Exit Function
        If b = ThreadBlock Then WaitsForMe = True: Exit Function
    Loop
End Function

' After Main, whose own forms are closed: until no thread runs, and with it no form of another one.
Public Sub CarryEnd()
    Dim k As Long, was As LongLong
    JobsOver
    LocksLeft
    ComHome
    If HomeNumber <> 0 Then
        was = AtomicExchange(mAwaits, VarPtr(ThreadsLive))
        k = AtomicAdd(mEnlisted, 1)
        Do While AtomicAdd(ThreadsLive, 0) > 0
            CarryServe
            If AtomicAdd(ThreadsLive, 0) = 0 Then Exit Do
            ' (the last ring is that of a thread which is gone after it: nobody would ring again)
            k = ComCall(mDoor, -1, DOOR_NEXT, 1000)
        Loop
        k = AtomicAdd(mEnlisted, -1)
        was = AtomicExchange(mAwaits, 0)
    End If
    ThreadsWait
End Sub
