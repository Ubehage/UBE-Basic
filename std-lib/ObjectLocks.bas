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
Private Const LK_NEXT As Long = 16         ' LongLong: the next free record's number, while this one is free
Private Const LK_LEVEL As Long = 24        ' LongLong: the call for another thread that its holder was in the middle of when it took it (Carry.CarryLevel), 0: none
Private Const LK_CHAIN As Long = 32        ' 16 bytes: the chain of COM's calls that it was in then (Carry.CarryChain)
Private Const LK_SIZE As Long = 64

Private TableLock As LongLong              ' guards what follows
Private Chunks(0 To 25) As LongLong
Private Used As Long                       ' how many records were ever given out
Private FreeNumber As Long                 ' the first free one that was used before, 0 for none
Private Lockers As Long                    ' the last thread number given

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
    SysLockEnter TableLock
    MemLongLong(r + LK_NEXT) = FreeNumber
    FreeNumber = Number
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
    If MemLong(r + LK_OWNER) = mine Then
        MemLongLong(r + LK_DEPTH) = MemLongLong(r + LK_DEPTH) + 1
        ObjLockEnter = True
        Exit Function
    End If
    If ProjectCarried Then
        If CarryLent(MemLong(r + LK_OWNER), MemLongLong(r + LK_LEVEL), r + LK_CHAIN) Then
            MemLongLong(r + LK_DEPTH) = MemLongLong(r + LK_DEPTH) + 1
            ObjLockEnter = True
            Exit Function
        End If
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
                    If WaitWhile(r + LK_GATE, 2, remain) Then i = 0
                Else
                    If SysWaitWhile(r + LK_GATE, 2, remain) Then i = 0
                End If
            Loop
        End If
    End If
    If ProjectCarried Then
        MemLongLong(r + LK_LEVEL) = CarryLevel()
        CarryChain r + LK_CHAIN
    End If
    MemLong(r + LK_OWNER) = mine
    MemLongLong(r + LK_DEPTH) = 1
    ObjLockEnter = True
End Function

' Gives the lock back that ObjLockEnter took. False when this thread does not hold it.
Public Function ObjLockLeave(ByVal P As LongLong) As Boolean
    Dim n As Long, r As LongLong, mine As Long, depth As LongLong
    If ObjForeign(P) Then Exit Function           ' its ObjLockEnter failed
    n = MemLong(P - MemLongLong(MemLongLong(P) - 8) + OBJ_LOCK)
    mine = MemLong(ThreadBlock + TB_LOCKER)
    If ProjectCarried Then
        If n = 0 Then Exit Function
        r = RecordOf(n)
        If mine = 0 Or MemLong(r + LK_OWNER) <> mine Then If Not CarryLent(MemLong(r + LK_OWNER), MemLongLong(r + LK_LEVEL), r + LK_CHAIN) Then Exit Function
    Else
        If n = 0 Or mine = 0 Then Exit Function
        r = RecordOf(n)
        If MemLong(r + LK_OWNER) <> mine Then Exit Function
    End If
    ObjLockLeave = True
    depth = MemLongLong(r + LK_DEPTH) - 1
    MemLongLong(r + LK_DEPTH) = depth
    If depth > 0 Then Exit Function
    MemLong(r + LK_OWNER) = 0
    If ProjectCarried Then
        If AtomicExchange(MemLong(r + LK_GATE), 0) = 2 Then WakeOne r + LK_GATE
    Else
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
