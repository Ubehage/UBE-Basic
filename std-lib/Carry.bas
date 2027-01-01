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
Public Const DOOR_ROOT As Long = 6        ' under mGate: DoorObject becomes the form that it belongs to, counted. 1: it is no form, and of none that there is
Public Const DOOR_FIRST As Long = 7       ' DoorObject is a form: what must be loaded before it is, and its address is put there (0: nothing). 1: an error
Public Const DOOR_LOOSE As Long = 8       ' 1: the form DoorObject is not loaded
Public Const DOOR_GIVE As Long = 9        ' under mGate: all of the form DoorObject gets the number DoorNumber
Public Const DOOR_POINT As Long = 10      ' as DOOR_RING: that home is to look which mouse pointer it has to show

' What CrossProc is asked, and the kinds of arguments that may be objects of other programs (CodeGen.CarryAway writes them).
Public Const CROSS_SEND As Long = 0       ' the caller: they go to the other thread
Public Const CROSS_TAKE As Long = 1       ' that one takes them
Public Const CROSS_RETURN As Long = 2     ' and sends back what it gives
Public Const CROSS_HAVE As Long = 3       ' the caller has that
Public Const CROSS_WAIT As Long = 4       ' the home waits
Public Const CROSS_TELLS As Long = 5      ' the window At is ADO's for its events: 1
Public Const CROSS_NOW As Long = 7        ' what ADO has to tell this thread is told now; the Boolean at At is True meanwhile
Public Const CROSS_BACK As Long = 6       ' as CROSS_RETURN, but there is no result
Public Const CROSS_BASE As Long = 8       ' this thread has just told COM of itself
Public Const CROSS_CHAIN As Long = 9      ' what this thread does now belongs to the chain of COM's calls whose 16 bytes are written to At
Public Const CROSS_LENT As Long = 10      ' 1: and this is it, and another thread began it
Public Const CROSS_NEAR As Long = 11      ' the object Shape, which COM lets other threads use, as the interface At for this one, to Records: the HRESULT
Public Const CROSS_GIVE As Long = 12      ' the thread that CallNew starts gets the arguments at At (Runtime.ThreadArgs)
Public Const CROSS_ARRIVE As Long = 13    ' and has them
Public Const CROSS_GONE As Long = 14      ' this thread ends
Public Const CROSS_VALUE As Long = 0      ' (added together)
Public Const CROSS_VARIANT As Long = 1
Public Const CROSS_REF As Long = 2
Public Const CROSS_RESULT As Long = 4
Public Const CROSS_ARRAY As Long = 8
Public Const CROSS_RECORD As Long = 16
Public Const CROSS_TEXT As Long = 32      ' a String: only freed when the member cannot be called
Public BeforeCall As LongLong             ' what the home does before each call: Feeds.CatchUpAll, once an ADO Recordset is shown
Public CrossProc As LongLong              ' SysCross.CrossObjects, once a thread uses COM
Public ComDoor As LongLong                ' SysCross.CallDoor: that of a thread which has no windows, but objects that COM calls

' A call, on the stack of the thread that waits for it.
Private Const CR_NEXT As Long = 0         ' LongLong: the one that came before it
Private Const CR_PROC As Long = 8         ' LongLong: Proc(block, frame) calls the member
Private Const CR_FRAME As Long = 16       ' LongLong: the member's arguments, the object first
Private Const CR_DONE As Long = 24        ' Long: 1 when it is done
Private Const CR_STATUS As Long = 28      ' Long: what the member returned, or BOUNCED; before that 1 when it needs no window (Class_Terminate)
Private Const CR_BLOCK As Long = 32       ' LongLong: the thread block of who waits
Private Const CR_ERR As Long = 40         ' the member's error (TB_ERRBYTES)
Private Const CR_THREAD As Long = 88      ' Long: the number of who waits, for the debugger
Private Const CR_SHAPE As Long = 96       ' LongLong: which arguments may be objects of other programs (CodeGen.CrossShape), 0 none
Private Const CR_CROSS As Long = 104      ' LongLong: and those that are on their way (SysCross)
Private Const CR_NUMBER As Long = 112     ' LongLong: the number of who waits, when that is a home and to be rung
Private Const CR_SLOT As Long = 120       ' LongLong: where the object has the number of its home
Private Const CR_UNDER As Long = 128      ' LongLong: the call that the waiting thread itself was in the middle of, 0: none
Private Const CR_OUTER As Long = 136      ' LongLong: the one that the home was in the middle of when it began this one
Private Const CR_TOP As Long = 17

Private Const BOUNCED As Long = 77        ' the object is no longer that home's: look again

Private Const TB_ERRBYTES As Long = 48    ' the program's Err is there in the thread block (Runtime)

Public Const OBJ_HOME As Long = 40        ' where an object has the number of its home (Compilation.LayoutFields)
Private Const NOBODY As LongLong = 1      ' there: no thread's
Private Const NONE As LongLong = 1        ' in mCalls: no call waits

' What a thread waits for that shows a form of another one modally, on its own stack.
Private Const WORD_NEXT As Long = 0       ' LongLong: the home's next one
Private Const WORD_FORM As Long = 8       ' LongLong: the form
Public Const WORD_GIVEN As Long = 16      ' Long: 1: it is closed or hidden, and its events are over
Private Const WORD_DUE As Long = 20       ' Long: 1: it is closed or hidden
Private Const WORD_BLOCK As Long = 24     ' LongLong: the thread block of who waits, and the call that one was in the middle of
Private Const WORD_LEVEL As Long = 32

Private PerFormThread mWords As LongLong
Private mAnyDoor As LongLong             ' one of them
Private PerFormThread mJobs As LongLong   ' the printers in whose document this thread is: blocks with the next one and the object
Private PerFormThread mHeld As LongLong   ' the calls to them that came in from others: they go back when the document is ended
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

Public PerFormThread HomeNumber As LongLong             ' this thread's, 0: it has no windows. No later thread gets it again
Private PerFormThread mOpen As Long       ' 1: this thread has its hidden window
Private mHomeBlock() As LongLong
Private mHomeOf() As LongLong
Private mHomeCount As Long
Private mLastHome As LongLong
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

' Proc(block, frame) is called on each other home, one after the other, while it gives 1 at the third LongLong of the frame: 0, A, and that. True: all did.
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
    If CrossProc <> 0 Then i = ComCall(CrossProc, -1, CROSS_GONE, 0, 0, 0)
    Do While mJobs <> 0
        i = ComCall(JobEnd, -1, MemLongLong(mJobs + 8))
    Loop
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
    DoorObject = Obj
    alone = (ComCall(Door, -1, DOOR_ROOT, 0) <> 0)
    root = DoorObject
    SysLockLeave mGate
    If Not alone Then
        ' (a child of an MDI form is where that one is, which is loaded before it)
        DoorObject = root
        k = ComCall(Door, -1, DOOR_FIRST, 0)
        first = DoorObject
        If k <> 0 Then ObjRelease root: Claim = -1: Exit Function
    End If
    SysLockEnter mGate
    n = MemLongLong(root + OBJ_HOME)
    If n = NOBODY Then
        n = me1
        If first <> 0 Then n = MemLongLong(first + OBJ_HOME)
        If n <> NOBODY Then
            MemLongLong(root + OBJ_HOME) = n
            If Not alone Then DoorObject = root: DoorNumber = n: k = ComCall(Door, -1, DOOR_GIVE, 0)
        End If
    End If
    If MemLongLong(Slot) = NOBODY Then MemLongLong(Slot) = n
    SysLockLeave mGate
    If n = me1 Then Claim = root Else ObjRelease root
End Function

' The member is done here, on the object that this thread has just got. Root is counted: that is given back.
Private Function Here(ByVal Proc As LongLong, ByVal Frame As LongLong, ByVal Root As LongLong) As Long
    Dim u(0 To 1) As LongLong
    UseForm VarPtr(u(0)), Root
    ObjRelease Root
    Here = ComCall(Proc, -1, ThreadBlock, Frame)
    FormUsed VarPtr(u(0))
End Function

' The member is done by the home with the number Owner.
Private Function SendTo(ByVal Proc As LongLong, ByVal Frame As LongLong, ByVal Door As LongLong, ByVal Shape As LongLong, ByVal Slot As LongLong, ByVal Owner As LongLong) As Long
    Dim r(0 To CR_TOP) As LongLong, p As LongLong, b As LongLong, last As LongLong, k As Long, goes As Boolean, ended As Boolean, moved As Boolean
    p = VarPtr(r(0))
    SysLockEnter mGate
    b = BlockOf(Owner)
    ended = (b = 0)
    moved = (MemLongLong(Slot) <> Owner)
    If b <> 0 Then goes = (Door <> 0 Or MemLong(VarPtr(mOpen) + b - ThreadBlock) <> 0)
    SysLockLeave mGate
    If moved Then SendTo = BOUNCED: Exit Function           ' (its thread gave it up since, and may have ended)
    If Not goes Then
        SendTo = -1
        If ended And Door <> 0 Then SendTo = 1: ErrSet 364, "", "Object was unloaded"
        Exit Function
    End If
    r(CR_SHAPE \ 8) = Shape                   ' (also while nobody uses COM: the member may be the first to do it)
    If CrossProc <> 0 And Shape <> 0 Then If ComCall(CrossProc, -1, CROSS_SEND, Shape, Frame, p + CR_CROSS) <> 0 Then SendTo = 1: ErrSet 430, "", "": Exit Function
    ComHome
    MemLongLong(p + CR_PROC) = Proc
    MemLongLong(p + CR_FRAME) = Frame
    MemLongLong(p + CR_BLOCK) = ThreadBlock
    MemLongLong(p + CR_NUMBER) = HomeNumber
    MemLongLong(p + CR_SLOT) = Slot
    MemLongLong(p + CR_UNDER) = mNow
    If Door = 0 Then MemLong(p + CR_STATUS) = 1
#If DebugBuild Then
    MemLong(p + CR_THREAD) = SysThreadId()
#End If
    SysLockEnter mGate
    ' (who gives the object up does it under mGate, and sends back what has come until then: LetGo)
    b = 0
    If MemLongLong(Slot) = Owner Then b = BlockOf(Owner)
    If b <> 0 Then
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
        ' (that one may need this one meanwhile)
        WaitWhile p + CR_DONE, 0, -1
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

' Use: two LongLongs on the stack of who calls, which FormUsed gets.
Public Sub UseForm(ByVal Use As LongLong, ByVal Root As LongLong)
    If Root <> 0 Then ObjAddRef Root
    MemLongLong(Use) = mUses
    MemLongLong(Use + 8) = Root
    mUses = Use
End Sub

Public Sub FormUsed(ByVal Use As LongLong)
    Dim root As LongLong, kept(0 To 5) As LongLong
    root = MemLongLong(Use + 8)
    mUses = MemLongLong(Use)
    If root = 0 Then Exit Sub
    MemCopy VarPtr(kept(0)), ThreadBlock, TB_ERRBYTES                       ' (the member's error is on its way)
    NoError
    CarryFree root
    ObjRelease root
    ErrClear
    MemCopy ThreadBlock, VarPtr(kept(0)), TB_ERRBYTES
End Sub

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
    DoorObject = Root: DoorNumber = NOBODY
    k = ComCall(mDoor, -1, DOOR_GIVE, 0)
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

' Who sent the call P, or who waits for that one, waits for this thread: it cannot end its document before.
Private Function ForMe(ByVal P As LongLong) As Boolean
    Dim q As LongLong
    If MemLongLong(P + CR_BLOCK) = ThreadBlock Then ForMe = True: Exit Function
    q = MemLongLong(P + CR_UNDER)
    Do While q <> 0
        If ForMe(q) Then ForMe = True: Exit Function
        q = MemLongLong(q + CR_OUTER)
    Loop
End Function

' Code of the library on this thread's stack is busy with the form.
Private Function InUse(ByVal Root As LongLong) As Boolean
    Dim u As LongLong
    u = mUses
    Do While u <> 0
        If MemLongLong(u + 8) = Root Then InUse = True: Exit Function
        u = MemLongLong(u)
    Loop
End Function

' ---- forms that are shown modally for other threads

Public Sub WordAsked(ByVal Word As LongLong, ByVal Form As LongLong, ByVal Block As LongLong, ByVal Level As LongLong)
    MemLongLong(Word + WORD_NEXT) = mWords
    MemLongLong(Word + WORD_FORM) = Form
    MemLongLong(Word + WORD_GIVEN) = 0
    MemLongLong(Word + WORD_BLOCK) = Block
    MemLongLong(Word + WORD_LEVEL) = Level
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
    p = mHeld
    Do While p <> 0
        n = MemLongLong(p + CR_NEXT)
        If MemLongLong(MemLongLong(p + CR_SLOT)) <> HomeNumber Then
            If last = 0 Then mHeld = n Else MemLongLong(last + CR_NEXT) = n
            Done p, BOUNCED
        Else
            last = p
        End If
        p = n
    Loop
    last = 0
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
    If mWaiting <> 0 Then RingMe                                            ' (SeeCalls took their ring)
End Sub

' A form object is about to go, and its controls hear of it: nobody may be looking for their form at that moment (DOOR_ROOT).
Public Sub CarryGate(ByVal Close1 As Boolean)
    If Close1 Then SysLockEnter mGate Else SysLockLeave mGate
End Sub

' ---------------------------------------------------------------- the home does what others ask

Private Sub Done(ByVal P As LongLong, ByVal Status As Long)
    Dim k As Long, n As LongLong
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

' Does what other threads wait for. It may be called in the middle of such a call, by the loop of a modal form for example.
' Those that come meanwhile ring again: threads that call without a pause do not keep the home here.
Public Sub CarryServe()
    Dim p As LongLong, n As Long, was As LongLong
    If HomeNumber = 0 Then Exit Sub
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
        p = mWaiting
        If p = 0 Then Exit Do
        mWaiting = MemLongLong(p + CR_NEXT)
        If mWaiting <> 0 Then RingMe                                        ' (this one may run a loop of its own)
        DoCall p
    Loop
    CarryTurn = was
    If mWaiting <> 0 Then RingMe
End Sub

' DoEvents where other threads use the windows: 10 milliseconds for them, then it goes on with the program.
Public Sub CarryEvents()
    Dim was As LongLong
    If HomeNumber = 0 Then SysDoEvents: Exit Sub
    was = CarryTurn
    CarryTurn = SysMilliseconds() + 10
    SysDoEvents
    CarryTurn = was
    CarryServe
End Sub

Private Sub DoCall(ByVal P As LongLong)
    Dim status As Long, kept(0 To 5) As LongLong, k As Long, u(0 To 1) As LongLong, root As LongLong
#If DebugBuild Then
    Dim debugged(0 To 3) As LongLong
#End If
    If MemLongLong(MemLongLong(P + CR_SLOT)) <> HomeNumber Then Done P, BOUNCED: Exit Sub
    ' (not its end: who would end the document after that?)
    If mJobs <> 0 And MemLong(P + CR_STATUS) = 0 Then
        If JobHas(MemLongLong(MemLongLong(P + CR_FRAME))) Then
            If Not ForMe(P) Then MemLongLong(P + CR_NEXT) = mHeld: mHeld = P: Exit Sub
        End If
    End If
#If DebugBuild Then
    DebugLend MemLongLong(P + CR_BLOCK), MemLong(P + CR_THREAD), VarPtr(debugged(0))
#End If
    MemCopy VarPtr(kept(0)), ThreadBlock, TB_ERRBYTES                       ' (an error of what the home does itself now stays as it is)
    NoError
    If MemLongLong(MemLongLong(P + CR_FRAME)) <> 0 Then
        SysLockEnter mGate
        DoorObject = MemLongLong(MemLongLong(P + CR_FRAME))
        k = ComCall(mDoor, -1, DOOR_ROOT, 0)
        root = DoorObject
        SysLockLeave mGate
    End If
    UseForm VarPtr(u(0)), root
    If root <> 0 Then ObjRelease root
    MemLongLong(P + CR_OUTER) = mNow
    mNow = P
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
    mNow = MemLongLong(P + CR_OUTER)
    If status = 1 Then
        MemCopy P + CR_ERR, ThreadBlock, TB_ERRBYTES
        NoError
    Else
        ErrClear
    End If
    FormUsed VarPtr(u(0))
    MemCopy ThreadBlock, VarPtr(kept(0)), TB_ERRBYTES
#If DebugBuild Then
    DebugTakeBack VarPtr(debugged(0))
#End If
    Done P, status
End Sub

#If DebugBuild Then
' The program is stopped, and so is this home: it does only what the debugger wants to know through another thread.
Public Sub CarryForDebugger()
    Dim p As LongLong, last As LongLong
    If HomeNumber = 0 Then Exit Sub
    SeeCalls
    p = mWaiting
    Do While p <> 0
        If DebugAsks(MemLongLong(p + CR_BLOCK)) Then Exit Do
        last = p
        p = MemLongLong(p + CR_NEXT)
    Loop
    If p <> 0 Then
        If last = 0 Then mWaiting = MemLongLong(p + CR_NEXT) Else MemLongLong(last + CR_NEXT) = MemLongLong(p + CR_NEXT)
        DoCall p
        If mWaiting <> 0 Then RingMe                   ' (a loop of the call's own may have used up the ring of one that still waits; without a call done, none is used up)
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

' ---------------------------------------------------------------- waiting: here, and only here

' Waits while the Long at Address is Value; Milliseconds -1: as long as it takes, True when it changed. A home draws its windows and does what others ask meanwhile.
' Clicks, keys and timers stay in the queue (owner's choice; with DOOR_NEXT they would come through).
' A thread that uses COM is a home too: its objects are called by others while it waits.
Public Function WaitWhile(ByVal Address As LongLong, ByVal Value As Long, ByVal Milliseconds As Long) As Boolean
    Dim last As LongLong, remain As Long, k As Long, was As LongLong
    ComHome
    If HomeNumber = 0 Then WaitWhile = SysWaitWhile(Address, Value, Milliseconds): Exit Function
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
        k = ComCall(mDoor, -1, DOOR_WAIT, remain)
    Loop
    k = AtomicAdd(mEnlisted, -1)
    was = AtomicExchange(mAwaits, was)
End Function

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

' The lock that thread Number has taken, while it was in the middle of the call Level itself, counts as this one's: that thread waits for what runs here now, or for
' what that runs for. It cannot go on before, so the two are never in it at once. Chain: where the record of the lock has what CarryChain wrote.
Public Function CarryLent(ByVal Number As Long, ByVal Level As LongLong, ByVal Chain As LongLong) As Boolean
    Dim w As LongLong
    If Number = 0 Then Exit Function
    If mNow <> 0 Then If Behind(mNow, Number, Level) Then CarryLent = True: Exit Function
    ' (or for the modal form that this thread is in an event of)
    w = mWords
    Do While w <> 0
        If InUse(MemLongLong(w + WORD_FORM)) Then If Waits(MemLongLong(w + WORD_BLOCK), MemLongLong(w + WORD_LEVEL), Number, Level) Then CarryLent = True: Exit Function
        w = MemLongLong(w + WORD_NEXT)
    Loop
    ' (or it waits for a call of COM's, to a control of another thread for instance, which ended up here)
    If CrossProc <> 0 Then If (MemLong(ThreadBlock + TB_COM) And 1) <> 0 And MemLongLong(Chain) <> 0 Then CarryLent = ComCall(CrossProc, -1, CROSS_LENT, 0, Chain, 0) <> 0
End Function

' For the record of a lock that this thread takes: COM's own number for the chain of calls that it is in, the same on all threads which the chain has come to;
' 0 without COM.
Public Sub CarryChain(ByVal Chain As LongLong)
    Dim k As Long
    MemLongLong(Chain) = 0
    If CrossProc <> 0 Then If (MemLong(ThreadBlock + TB_COM) And 1) <> 0 Then k = ComCall(CrossProc, -1, CROSS_CHAIN, 0, Chain, 0)
End Sub

' The thread with that block, which was in the middle of the call Under when it began to wait for this one, is thread Number and has the lock from before, or waits for
' one of which that holds.
Private Function Waits(ByVal Block As LongLong, ByVal Under As LongLong, ByVal Number As Long, ByVal Level As LongLong) As Boolean
    Dim q As LongLong
    If MemLong(Block + TB_LOCKER) = Number Then
        ' (what that thread took in a call which it does while it waits is no business of this one)
        q = Under
        Do
            If q = Level Then Waits = True: Exit Function
            If q = 0 Then Exit Do
            q = MemLongLong(q + CR_OUTER)
        Loop
    End If
    If Under <> 0 Then Waits = Behind(Under, Number, Level)
End Function

Private Function Behind(ByVal P As LongLong, ByVal Number As Long, ByVal Level As LongLong) As Boolean
    Do While P <> 0
        If Waits(MemLongLong(P + CR_BLOCK), MemLongLong(P + CR_UNDER), Number, Level) Then Behind = True: Exit Function
        P = MemLongLong(P + CR_OUTER)
    Loop
End Function

' ---------------------------------------------------------------- the end

' After Main, whose own forms are closed: until no thread runs, and with it no form of another one.
Public Sub CarryEnd()
    Dim k As Long, was As LongLong
    ComHome
    If HomeNumber <> 0 Then
        was = AtomicExchange(mAwaits, VarPtr(ThreadsLive))
        k = AtomicAdd(mEnlisted, 1)
        Do While AtomicAdd(ThreadsLive, 0) > 0
            k = ComCall(mDoor, -1, DOOR_NEXT, -1)
        Loop
        k = AtomicAdd(mEnlisted, -1)
        was = AtomicExchange(mAwaits, 0)
    End If
    ThreadsWait
End Sub
