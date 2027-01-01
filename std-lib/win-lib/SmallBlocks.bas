Attribute VB_Name = "SmallBlocks"
' Memory for blocks of up to 512 bytes: strings, objects, small arrays (compiler/DESIGN.md "Small blocks"). Windows' heap makes threads wait
' for each other at every string; here each thread takes from lists of its own and gives back to them, also what another thread took.
'
' There are 32 sizes, 16 bytes apart. For each a thread has two lists: the one in use, and a full one or none. Full lists go to the
' store that all threads share and come from it, so threads meet there only once in many blocks. All blocks lie in one range of
' addresses, in pages of 64 KB that begin with the number of their size: an address alone tells where a block belongs.
Option Explicit

Private Declare Function VirtualAlloc Lib "kernel32" (ByVal Address As LongPtr, ByVal Size As LongPtr, ByVal Kind As Long, _
    ByVal Protect As Long) As LongPtr

Private Declare Function VirtualFree Lib "kernel32" (ByVal Address As LongPtr, ByVal Size As LongPtr, ByVal Kind As Long) As Long

Public Const SMALL_MOST As Long = 512
Private Const PAGE As Long = 65536
Private Const PAGE_HEAD As Long = 64
Private Const RANGE_SIZE As LongLong = 274877906944^      ' 256 GB of addresses; memory comes only with use
Private Const GROW As Long = 1048576

' A thread's lists lie before its own block (SysWin.SysBlockNew); of one size:
' +0 the first block of the list in use, +8 how many it has at most, +16 the first block of the full list
Private Const L_SIZE As Long = 24
Private Const L_COUNT As Long = 8
Private Const L_FULL As Long = 16
Public Const SMALL_LISTS As Long = 768                    ' 32 * L_SIZE

' The store is in the first page of the range (an array of a module would need memory for itself first). For each size:
' +0 its lock, +8 the first full list (a list's second word leads to the next list),
' +16 where the page being
' cut has its next block, +24 its end
Private Const S_SIZE As Long = 64                         ' (a cache line for each)
Private Const S_FULL As Long = 8
Private Const S_AT As Long = 16
Private Const S_END As Long = 24

Private mBase As LongLong          ' the range, 0 until the first block; its first page is the store
Private mNext As LongLong          ' its next free page
Private mReady As LongLong         ' the end of what Windows has given memory for
Private mGrowLock As LongLong

' A block of Bytes bytes, not filled in; 0 when there is no memory.
Public Function SmallNew(ByVal Bytes As LongLong) As LongLong
    Dim k As LongLong, l As LongLong
    k = ShiftRight(Bytes + 15, 4)
    If k = 0 Then k = 1
    If ThreadBlock = 0 Then SmallNew = NoThread(k): Exit Function
    l = ThreadBlock - SMALL_LISTS + (k - 1) * L_SIZE
    SmallNew = MemLongLong(l)
    If SmallNew = 0 Then
        SmallNew = Refill(l, k)
        If SmallNew = 0 Then Exit Function
    End If
    MemLongLong(l) = MemLongLong(SmallNew)
    MemLongLong(l + L_COUNT) = MemLongLong(l + L_COUNT) - 1
End Function

' True when Address was one of these blocks; it is free now.
Public Function SmallFree(ByVal Address As LongLong) As Boolean
    Dim k As LongLong, l As LongLong
    If Address < mBase Or Address >= mBase + RANGE_SIZE Or mBase = 0 Then Exit Function
    SmallFree = True
    k = MemLong(Address And Not 65535^)
    If ThreadBlock = 0 Then MemLongLong(Address) = 0: StorePut k, Address: Exit Function
    l = ThreadBlock - SMALL_LISTS + (k - 1) * L_SIZE
    If MemLongLong(l + L_COUNT) >= Batch(k) Then
#If LockCheck Then
        Dim was As LongLong
        was = LocksAside()
#End If
        If MemLongLong(l + L_FULL) <> 0 Then StorePut k, MemLongLong(l + L_FULL)
#If LockCheck Then
        LocksBack was
#End If
        MemLongLong(l + L_FULL) = MemLongLong(l)
        MemLongLong(l) = 0
        MemLongLong(l + L_COUNT) = 0
    End If
    MemLongLong(Address) = MemLongLong(l)
    MemLongLong(l) = Address
    MemLongLong(l + L_COUNT) = MemLongLong(l + L_COUNT) + 1
End Function

' The thread ends: its lists go to the store.
Public Sub SmallLeave()
    Dim k As Long, l As LongLong
    For k = 1 To 32
        l = ThreadBlock - SMALL_LISTS + (k - 1) * L_SIZE
        If MemLongLong(l) <> 0 Then StorePut k, MemLongLong(l)
        If MemLongLong(l + L_FULL) <> 0 Then StorePut k, MemLongLong(l + L_FULL)
        MemLongLong(l) = 0: MemLongLong(l + L_COUNT) = 0: MemLongLong(l + L_FULL) = 0
    Next
End Sub

' All blocks go.
Public Sub SmallGone()
    If mBase <> 0 Then VirtualFree mBase, 0, &H8000&
End Sub

' How many blocks a full list has.
Private Function Batch(ByVal K As LongLong) As LongLong
    Batch = 512 \ K
    If Batch > 64 Then Batch = 64
End Function

' The thread's list is empty: its full one, else one from the store (which may have fewer blocks than a full one), else new blocks.
Private Function Refill(ByVal L As LongLong, ByVal K As LongLong) As LongLong
    Refill = MemLongLong(L + L_FULL)
    MemLongLong(L + L_FULL) = 0
#If LockCheck Then
    Dim was As LongLong
    was = LocksAside()
#End If
    If Refill = 0 Then Refill = StoreTake(K)
#If LockCheck Then
    LocksBack was
#End If
    MemLongLong(L) = Refill
    MemLongLong(L + L_COUNT) = Batch(K)
End Function

Private Function NoThread(ByVal K As LongLong) As LongLong
    NoThread = StoreTake(K)
    If NoThread = 0 Then Exit Function
    If MemLongLong(NoThread) <> 0 Then StorePut K, MemLongLong(NoThread)
End Function

Private Sub StorePut(ByVal K As LongLong, ByVal First As LongLong)
    Dim s As LongLong
    s = mBase + (K - 1) * S_SIZE
    SysLockEnterAt s
    MemLongLong(First + 8) = MemLongLong(s + S_FULL)
    MemLongLong(s + S_FULL) = First
    SysLockLeaveAt s
End Sub

Private Function StoreTake(ByVal K As LongLong) As LongLong
    Dim s As LongLong, p As LongLong, last As LongLong, size As LongLong
    If mBase = 0 Then If Not RangeMade() Then Exit Function
    s = mBase + (K - 1) * S_SIZE
    size = K * 16
    SysLockEnterAt s
    StoreTake = MemLongLong(s + S_FULL)
    If StoreTake <> 0 Then
        MemLongLong(s + S_FULL) = MemLongLong(StoreTake + 8)
        SysLockLeaveAt s
        Exit Function
    End If
    If MemLongLong(s + S_AT) + size > MemLongLong(s + S_END) Then
#If LockCheck Then
        Dim was As LongLong
        was = LocksAside()
#End If
        p = NewPage()
#If LockCheck Then
        LocksBack was
#End If
        If p = 0 Then SysLockLeaveAt s: Exit Function
        MemLong(p) = K
        MemLongLong(s + S_AT) = p + PAGE_HEAD
        MemLongLong(s + S_END) = p + PAGE
    End If
    p = MemLongLong(s + S_AT)
    last = p + (Batch(K) - 1) * size
    Do While last + size > MemLongLong(s + S_END)
        last = last - size
    Loop
    MemLongLong(s + S_AT) = last + size
    SysLockLeaveAt s
    StoreTake = p
    Do While p < last
        MemLongLong(p) = p + size
        p = p + size
    Loop
    MemLongLong(last) = 0
End Function

Private Function RangeMade() As Boolean
    Dim p As LongLong
    SysLockEnter mGrowLock
    If mBase = 0 Then
        p = VirtualAlloc(0, RANGE_SIZE, &H2000, 1)                 ' MEM_RESERVE, PAGE_NOACCESS
        If p <> 0 Then
            If VirtualAlloc(p, GROW, &H1000, 4) <> 0 Then          ' MEM_COMMIT, PAGE_READWRITE
                mNext = p + PAGE
                mReady = p + GROW
                mBase = p
            End If
        End If
    End If
    RangeMade = mBase <> 0
    SysLockLeave mGrowLock
End Function

Private Function NewPage() As LongLong
    SysLockEnter mGrowLock
    If mNext = mReady And mReady < mBase + RANGE_SIZE Then
        If VirtualAlloc(mReady, GROW, &H1000, 4) <> 0 Then mReady = mReady + GROW
    End If
    If mNext < mReady Then NewPage = mNext: mNext = mNext + PAGE
    SysLockLeave mGrowLock
End Function
