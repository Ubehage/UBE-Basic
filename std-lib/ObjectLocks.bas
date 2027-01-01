Attribute VB_Name = "ObjectLocks"
' The locks of objects: SyncLock and Mutex (compiler/DESIGN.md "SyncLock"). Only std-lib sees these names (Internal= in UBECore.ube).
'
' An object that was ever locked has the number of its lock record at +36; the record is given back when the object is freed
' (ClassGen's $destroy). The records are in chunks that are never freed and double in size: 64, 128, 256 ..., so a record never
' moves, and a thread may still look at one whose object is gone.
Option Explicit

Private Const OBJ_LOCK As Long = 36        ' in an object: Long, the number of its lock record, 0 for none
Public Const TB_LOCKER As Long = 60       ' in the thread block: Long, the thread's number as an owner of locks, 0 until it locks one

' A record. It takes a cache line of its own, so locks that are near each other do not slow each other down.
Private Const LK_GATE As Long = 0          ' Long: 0 free, 1 held, 2 held and there may be threads waiting
Private Const LK_OWNER As Long = 4         ' Long: the number of the thread that holds it (0 for none)
Private Const LK_DEPTH As Long = 8         ' LongLong: how many times it does
Private Const LK_NEXT As Long = 16         ' LongLong: the next free record's number, while this one is free; the next record of Carry.HeldLocks, while it is held
Private Const LK_LEVEL As Long = 24        ' LongLong: the call for another thread that its holder was in the middle of when it took it (Carry.CarryLevel), 0: none
Private Const LK_CHAIN As Long = 32        ' 16 bytes: the chain of COM's calls that it was in then (Carry.CarryChain)
Private Const LK_BLOCK As Long = 48        ' LongLong: the thread block of its holder, 0: that has ended
Private Const LK_LIST As Long = 56         ' Long: 1: it is in HeldLocks of a thread; +2: the object is gone, and that thread gives the record back
Private Const LK_TURN As Long = 60         ' Long: how often somebody took it
Private Const LK_SIZE As Long = 64

Private TableLock As LongLong              ' guards what follows
Private Chunks(0 To 25) As LongLong
Private Used As Long                       ' how many records were ever given out
Private FreeNumber As Long                 ' the first free one that was used before, 0 for none
Private Lockers As Long                    ' the last thread number given

' ---- what Carry has to know of them: a thread that holds one does not let others' work in while it waits

' This thread has a lock. (Those whose object is gone are no locks any more.)
Public Function LocksHere() As Boolean
    Dim r As LongLong
    Do While HeldLocks <> 0
        r = HeldLocks
        If AtomicAdd(MemLong(r + LK_LIST), 0) = 1 Then LocksHere = True: Exit Function
        HeldLocks = MemLongLong(r + LK_NEXT)
        Unlist r
    Loop
End Function

' The record R is in no list any more.
Private Sub Unlist(ByVal R As LongLong)
    If AtomicAdd(MemLong(R + LK_LIST), -1) = 2 Then GiveRecord R
End Sub

' The locks that this thread took in the middle of Node, and did not give back, are of Node no longer but of what lies below it, Below. COM: of the chain that it is in now.
Public Sub LocksMove(ByVal Node As LongLong, ByVal Below As LongLong)
    Dim r As LongLong
    r = HeldLocks
    Do While r <> 0
        If MemLongLong(r + LK_LEVEL) = Node Then MemLongLong(r + LK_LEVEL) = Below: CarryChain r + LK_CHAIN
        r = MemLongLong(r + LK_NEXT)
    Loop
End Sub

' Of the locks taken after First those of COM's chain Chain are of Into from now on.
Public Sub LocksChain(ByVal Chain As LongLong, ByVal Into As LongLong, ByVal First As LongLong)
    Dim r As LongLong
    r = HeldLocks
    Do While r <> 0 And r <> First
        If MemLongLong(r + LK_CHAIN) = MemLongLong(Chain) And MemLongLong(r + LK_CHAIN + 8) = MemLongLong(Chain + 8) Then MemCopy r + LK_CHAIN, Into, 16
        r = MemLongLong(r + LK_NEXT)
    Loop
End Sub

' The thread ends. What it did not give back stays locked, as it always was.
Public Sub LocksLeft()
    Dim r As LongLong
    Do While HeldLocks <> 0
        r = HeldLocks
        HeldLocks = MemLongLong(r + LK_NEXT)
        MemLongLong(r + LK_BLOCK) = 0
        Unlist r
    Loop
End Sub

' The thread does not go on with the code that took them, and the program ends: they are free for what is still to be done.
Public Sub LocksOver()
    Dim r As LongLong, n As Long
    Do While HeldLocks <> 0
        r = HeldLocks
        HeldLocks = MemLongLong(r + LK_NEXT)
        If AtomicAdd(MemLong(r + LK_LIST), 0) = 1 Then
            MemLongLong(r + LK_DEPTH) = 0
            MemLongLong(r + LK_BLOCK) = 0
            n = AtomicAdd(MemLong(r + LK_LIST), -1)
            n = AtomicExchange(MemLong(r + LK_OWNER), 0)
            If AtomicExchange(MemLong(r + LK_GATE), 0) = 2 Then WakeOne r + LK_GATE
        Else
            Unlist r
        End If
    Loop
End Sub

' This thread may use the lock that is held: it holds it itself, or the holder waits for what runs here.
Private Function Within(ByVal R As LongLong, ByVal Mine As Long) As Boolean
    Dim turn As Long, owner As Long, level As LongLong, chain(0 To 1) As LongLong
    turn = AtomicAdd(MemLong(R + LK_TURN), 0)
    owner = AtomicAdd(MemLong(R + LK_OWNER), 0)
    If owner = 0 Then Exit Function
    If owner = Mine And CarryApart = 0 Then Within = True: Exit Function
    level = AtomicAdd(MemLongLong(R + LK_LEVEL), 0)
    chain(0) = MemLongLong(R + LK_CHAIN): chain(1) = MemLongLong(R + LK_CHAIN + 8)
    ' (another thread took it meanwhile: then the holder does not wait for this one)
    If AtomicAdd(MemLong(R + LK_TURN), 0) <> turn Then Exit Function
    Within = CarryLent(owner, level, VarPtr(chain(0)))
End Function

Private Function RecordOf(ByVal Number As Long) As LongLong
    Dim k As Long, first As Long, size As Long
    size = 64
    Do While Number > first + size
        first = first + size
        size = size * 2
        k = k + 1
    Loop
    RecordOf = Chunks(k) + CLngLng(Number - first - 1) * LK_SIZE
End Function

' Gives the object that starts at Obj a lock record, unless another thread was faster. 0: there is no memory for one.
Private Function LockNumber(ByVal Obj As LongLong) As Long
    Dim n As Long, k As Long, last As Long, size As Long, p As LongLong
    SysLockEnter TableLock
    n = MemLong(Obj + OBJ_LOCK)
    If n = 0 Then
        If FreeNumber <> 0 Then
            n = FreeNumber
            FreeNumber = MemLongLong(RecordOf(n) + LK_NEXT)
        ElseIf Used < 2147483583 Then
            size = 64: last = 64
            Do While Used >= last
                k = k + 1
                size = size * 2
                If last > 2147483647 - size Then last = 2147483647 Else last = last + size
            Loop
            If Chunks(k) = 0 Then
                p = SysAlloc(CLngLng(size) * LK_SIZE)
                Chunks(k) = p
            End If
            If Chunks(k) <> 0 Then
                Used = Used + 1
                n = Used
            End If
        End If
        If n <> 0 Then k = AtomicExchange(MemLong(Obj + OBJ_LOCK), n)
    End If
    SysLockLeave TableLock
    LockNumber = n
End Function

' The object is freed: so is its lock (held or not: nobody can wait for it any more).
Public Sub ObjLockFree(ByVal Number As Long)
    Dim r As LongLong
    r = RecordOf(Number)
    MemLong(r + LK_GATE) = 0
    MemLong(r + LK_OWNER) = 0
    MemLongLong(r + LK_DEPTH) = 0
    If ProjectCarried Then
        ' (the thread that holds it has it in its list)
        If AtomicAdd(MemLong(r + LK_LIST), 2) = 3 Then Exit Sub
        MemLong(r + LK_LIST) = 0
    End If
    SysLockEnter TableLock
    MemLongLong(r + LK_NEXT) = FreeNumber
    FreeNumber = Number
    SysLockLeave TableLock
End Sub

Private Sub GiveRecord(ByVal R As LongLong)
    Dim k As Long, first As Long, size As Long
    MemLong(R + LK_LIST) = 0
    SysLockEnter TableLock
    size = 64
    Do Until R >= Chunks(k) And R < Chunks(k) + CLngLng(size) * LK_SIZE And Chunks(k) <> 0
        first = first + size
        size = size * 2
        k = k + 1
    Loop
    MemLongLong(R + LK_NEXT) = FreeNumber
    FreeNumber = first + 1 + (R - Chunks(k)) \ LK_SIZE
    SysLockLeave TableLock
End Sub

' Locks the object that P points into for this thread; waits up to Milliseconds for it (-1: no limit). False when the time ran out.
Public Function ObjLockEnter(ByVal P As LongLong, ByVal Milliseconds As Long) As Boolean
    Dim obj As LongLong, n As Long, r As LongLong, mine As Long, i As Long, last As LongLong, remain As LongLong
    If ObjForeign(P) Then RaiseNumber 13
    obj = P - MemLongLong(MemLongLong(P) - 8)
    n = MemLong(obj + OBJ_LOCK)
    If n = 0 Then
        n = LockNumber(obj)
        If n = 0 Then RaiseNumber 7
    End If
    r = RecordOf(n)
    mine = MemLong(ThreadBlock + TB_LOCKER)
    If mine = 0 Then
        mine = AtomicAdd(Lockers, 1)
        MemLong(ThreadBlock + TB_LOCKER) = mine
    End If
    If ProjectCarried Then
        If Within(r, mine) Then
            MemLongLong(r + LK_DEPTH) = MemLongLong(r + LK_DEPTH) + 1
            ObjLockEnter = True
            Exit Function
        End If
    ElseIf MemLong(r + LK_OWNER) = mine Then
        MemLongLong(r + LK_DEPTH) = MemLongLong(r + LK_DEPTH) + 1
        ObjLockEnter = True
        Exit Function
    End If
    If AtomicCompareExchange(MemLong(r + LK_GATE), 1, 0) <> 0 Then
        If Milliseconds = 0 Then Exit Function
        If Milliseconds > 0 Then last = SysMilliseconds() + Milliseconds
        ' most locks are held for a moment only: a few more tries before the thread sleeps
        For i = 1 To 50
            If AtomicCompareExchange(MemLong(r + LK_GATE), 1, 0) = 0 Then Exit For
        Next
        If i > 50 Then
            remain = -1
            Do While AtomicExchange(MemLong(r + LK_GATE), 2) <> 0
                If Milliseconds > 0 Then
                    remain = last - SysMilliseconds()
                    If remain <= 0 Then Exit Function
                End If
                If ProjectCarried Then
                    If WaitWhile(r + LK_GATE, 2, remain, WAIT_LOCK, r + LK_OWNER) Then i = 0
                Else
                    If SysWaitWhile(r + LK_GATE, 2, remain) Then i = 0
                End If
            Loop
        End If
    End If
    If ProjectCarried Then
        i = AtomicAdd(MemLong(r + LK_TURN), 1)
        MemLongLong(r + LK_LEVEL) = CarryLevel()
        CarryChain r + LK_CHAIN
        MemLongLong(r + LK_BLOCK) = ThreadBlock
        MemLongLong(r + LK_NEXT) = HeldLocks
        HeldLocks = r
        i = AtomicAdd(MemLong(r + LK_LIST), 1)
        MemLongLong(r + LK_DEPTH) = 1
        i = AtomicExchange(MemLong(r + LK_OWNER), mine)
    Else
        MemLong(r + LK_OWNER) = mine
        MemLongLong(r + LK_DEPTH) = 1
    End If
    ObjLockEnter = True
End Function

' Gives the lock back that ObjLockEnter took. False when this thread does not hold it.
Public Function ObjLockLeave(ByVal P As LongLong) As Boolean
    Dim n As Long, r As LongLong, mine As Long, depth As LongLong, at As LongLong, block As LongLong
    If ObjForeign(P) Then Exit Function           ' its ObjLockEnter failed
    n = MemLong(P - MemLongLong(MemLongLong(P) - 8) + OBJ_LOCK)
    mine = MemLong(ThreadBlock + TB_LOCKER)
    If ProjectCarried Then
        If n = 0 Then Exit Function
        r = RecordOf(n)
        If Not Within(r, mine) Then Exit Function
    Else
        If n = 0 Or mine = 0 Then Exit Function
        r = RecordOf(n)
        If MemLong(r + LK_OWNER) <> mine Then Exit Function
    End If
    ObjLockLeave = True
    depth = MemLongLong(r + LK_DEPTH) - 1
    MemLongLong(r + LK_DEPTH) = depth
    If depth > 0 Then Exit Function
    If ProjectCarried Then
        ' (the holder's list: when that is another thread, it waits for this one)
        block = MemLongLong(r + LK_BLOCK)
        If block <> 0 Then
            at = VarPtr(HeldLocks) + block - ThreadBlock
            Do While MemLongLong(at) <> 0 And MemLongLong(at) <> r
                at = MemLongLong(at) + LK_NEXT
            Loop
            If MemLongLong(at) = r Then MemLongLong(at) = MemLongLong(r + LK_NEXT): depth = AtomicAdd(MemLong(r + LK_LIST), -1)
        End If
        n = AtomicExchange(MemLong(r + LK_OWNER), 0)
        If AtomicExchange(MemLong(r + LK_GATE), 0) = 2 Then WakeOne r + LK_GATE
        If block = ThreadBlock Then CarryUnlocked
    Else
        MemLong(r + LK_OWNER) = 0
        If AtomicExchange(MemLong(r + LK_GATE), 0) = 2 Then SysWakeOne r + LK_GATE
    End If
End Function

' ---- what the compiler calls for SyncLock ... End SyncLock (CodeGen.GenSyncLock)

Public Sub SyncEnter(ByVal P As LongLong)
    Dim ok As Boolean
#If DebugBuild Then
    ' (a value that the debugger asked for must not wait for ever for a thread that is held)
    If DebugQuiet <> 0 Then
        Do Until ObjLockEnter(P, 20)
            If GivesUp() Then RaiseNumber 18
        Loop
        Exit Sub
    End If
#End If
    ok = ObjLockEnter(P, -1)
End Sub

' (0: the block holds nothing)
Public Sub SyncLeave(ByVal P As LongLong)
    Dim ok As Boolean
    If P <> 0 Then ok = ObjLockLeave(P)
End Sub

' The object in the Variant V, counted for the caller. Error 13 when it holds none, 91 for Nothing.
Public Function SyncTarget(ByVal V As LongLong) As LongLong
    Dim p As LongLong
    If (MemInteger(V) And &H7FFF&) <> 9 Then RaiseNumber 13
    p = MemLongLong(V + 8)
    If p = 0 Then RaiseNumber 91
    ObjAddRef p
    SyncTarget = p
End Function
