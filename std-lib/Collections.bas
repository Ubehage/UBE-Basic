Attribute VB_Name = "Collections"
' How a Collection keeps its items (vb6-lang/14-interaction-info-errors.md "Collection"). The class Collection holds the
' address of a record; everything here works on that record.
' An item is a node. The nodes are linked in their order, which For Each follows, and their addresses are also in blocks,
' so that c(i) is found at once: a block holds up to 512 addresses, and Blocks says for every block where it is and how
' many items are before it. Keys are in a hash table, by the sort key of their text without case (TextOrder.TextKey).
' Reading changes nothing in the record (only the list of running For Each, which has a lock), so threads may read one
' Collection together; a thread that changes it while others use it needs the program's own Mutex, as all objects.
Option Explicit

Private mNone As LongLong                   ' see CollNone

Private Const C_FIRST As Long = 0           ' the first and the last node
Private Const C_LAST As Long = 8
Private Const C_COUNT As Long = 16
Private Const C_BLOCKS As Long = 24         ' Blocks: (block, items before it), 16 bytes each
Private Const C_BLOCKN As Long = 32         ' how many blocks, and the room of Blocks
Private Const C_BLOCKROOM As Long = 40
Private Const C_FIRSTROOM As Long = 48      ' the room of the block while it is the only one
Private Const C_SHIFTFROM As Long = 56      ' from this block on, the items before it are C_SHIFT more than Blocks says
Private Const C_SHIFT As Long = 64
Private Const C_HASH As Long = 72           ' the hash table (addresses of nodes), its size (a power of 2), the keyed items
Private Const C_HASHSIZE As Long = 80
Private Const C_KEYED As Long = 88
Private Const C_ORDER As Long = 96          ' the order of the keys + 1, set by the first key (0: none yet)
Private Const C_EACH As Long = 104          ' the running For Each loops, and the lock of their list
Private Const C_LOCK As Long = 112
Private Const C_CHUNKS As Long = 120        ' the memory of the nodes: the newest chunk, its first place never used and its end,
Private Const C_FRESH As Long = 128         ' how many nodes it is for, and the nodes free again (linked by N_NEXT)
Private Const C_CHUNKEND As Long = 136
Private Const C_CHUNKROOM As Long = 144
Private Const C_FREE As Long = 152
Private Const C_SIZE As Long = 160

' A node: the item (a Variant), then these.
Private Const N_BLOCK As Long = 24
Private Const N_NEXT As Long = 32
Private Const N_PREV As Long = 40
Private Const N_KEY As Long = 48            ' a String of bytes, 0: no key (N_KEYED tells an empty one)
Private Const N_HASH As Long = 56
Private Const N_CHAIN As Long = 64          ' the next node with the same place in the hash table
Private Const N_KEYED As Long = 72
Private Const N_SIZE As Long = 80

' A block: +0 its number in Blocks, +8 how many places are free before its first node (they come from removing at its
' front), +16 the places for the addresses of its nodes.
Private Const B_FREE As Long = 8
Private Const B_NODES As Long = 16
Private Const FULL As Long = 512

' Nodes come from chunks (+0 the chunk before it, +16 the nodes), the first for 4 nodes, each next for twice as many up to
' 512: they lie together, which makes For Each over many items several times as fast as memory from anywhere.
Private Const H_NODES As Long = 16

' A running For Each: the node it gives next, and its links in the Collection's list.
Private Const E_NODE As Long = 0
Private Const E_NEXT As Long = 8
Private Const E_PREV As Long = 16
Private Const E_FOREIGN As Long = 24        ' the enumerator of an object of another program (SysCom): then there is no node
Private Const E_SIZE As Long = 32

Private Const VT_NULL As Long = 1
Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_ERROR As Long = 10
Private Const VT_RECORD As Long = 36
Private Const VT_LONG128 As Long = 128

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

' ---------------------------------------------------------------- the record

Public Function CollNew() As LongLong
    CollNew = MemAlloc(C_SIZE)
End Function

' The empty record of every Collection that has ended. (Two threads that come here first at once make two: that does no harm.)
Public Function CollNone() As LongLong
    If mNone = 0 Then mNone = CollNew()
    CollNone = mNone
End Function

' No one can reach the Collection any more; its items go one by one, the first first.
Public Sub CollFree(ByVal C As LongLong)
    Dim n As LongLong, k As LongLong, after As LongLong
    n = MemLongLong(C + C_FIRST)
    Do While n <> 0
        after = MemLongLong(n + N_NEXT)
        StrFree MemLongLong(n + N_KEY)
        VarFree n
        n = after
    Loop
    ChunksFree MemLongLong(C + C_CHUNKS)
    For k = 0 To MemLongLong(C + C_BLOCKN) - 1
        MemFree MemLongLong(MemLongLong(C + C_BLOCKS) + 16 * k)
    Next
    MemFree MemLongLong(C + C_BLOCKS)
    MemFree MemLongLong(C + C_HASH)
    MemFree C
End Sub

Public Function CollCount(ByVal C As LongLong) As LongLong
    CollCount = MemLongLong(C + C_COUNT)
End Function

Private Sub ChunksFree(ByVal H As LongLong)
    Dim before As LongLong
    Do While H <> 0
        before = MemLongLong(H)
        MemFree H
        H = before
    Loop
End Sub

' A node with nothing in it (its links are for the caller to set).
Private Function NodeNew(ByVal C As LongLong) As LongLong
    Dim n As LongLong, h As LongLong, room As LongLong
    n = MemLongLong(C + C_FREE)
    If n <> 0 Then
        MemLongLong(C + C_FREE) = MemLongLong(n + N_NEXT)
        NodeNew = n
        Exit Function
    End If
    n = MemLongLong(C + C_FRESH)
    If n = MemLongLong(C + C_CHUNKEND) Then
        room = MemLongLong(C + C_CHUNKROOM) * 2
        If room = 0 Then room = 4
        If room > 512 Then room = 512
        h = MemAlloc(H_NODES + room * N_SIZE)
        MemLongLong(h) = MemLongLong(C + C_CHUNKS)
        MemLongLong(C + C_CHUNKS) = h
        MemLongLong(C + C_CHUNKROOM) = room
        n = h + H_NODES
        MemLongLong(C + C_CHUNKEND) = n + room * N_SIZE
    End If
    MemLongLong(C + C_FRESH) = n + N_SIZE
    NodeNew = n
End Function

' Node N, which is in no list any more, is free again; then its value goes, which may run a Class_Terminate that uses the
' Collection. When no item is left all chunks but the newest go.
Private Sub NodeFree(ByVal C As LongLong, ByVal N As LongLong)
    Dim b As Box, h As LongLong
    b.Word = MemLongLong(N)
    b.Value = MemLongLong(N + 8)
    b.More = MemLongLong(N + 16)
    StrFree MemLongLong(N + N_KEY)
    MemZero N, N_SIZE
    MemLongLong(N + N_NEXT) = MemLongLong(C + C_FREE)
    MemLongLong(C + C_FREE) = N
    If MemLongLong(C + C_COUNT) = 0 Then
        h = MemLongLong(C + C_CHUNKS)
        ChunksFree MemLongLong(h)
        MemLongLong(h) = 0
        MemLongLong(C + C_FREE) = 0
        MemLongLong(C + C_FRESH) = h + H_NODES
    End If
    VarFree VarPtr(b)
End Sub

' ---------------------------------------------------------------- places

' How many items are before block K.
Private Function BlockStart(ByVal C As LongLong, ByVal K As LongLong) As LongLong
    BlockStart = MemLongLong(MemLongLong(C + C_BLOCKS) + 16 * K + 8)
    If K >= MemLongLong(C + C_SHIFTFROM) Then BlockStart = BlockStart + MemLongLong(C + C_SHIFT)
End Function

Private Function BlockUsed(ByVal C As LongLong, ByVal K As LongLong) As LongLong
    If K + 1 < MemLongLong(C + C_BLOCKN) Then BlockUsed = BlockStart(C, K + 1) Else BlockUsed = MemLongLong(C + C_COUNT)
    BlockUsed = BlockUsed - BlockStart(C, K)
End Function

' The blocks after K have By items more before them. What changes near the last such change costs little (a Collection used
' as a queue changes only at its ends), else the numbers between the two places are written out.
Private Sub ShiftAfter(ByVal C As LongLong, ByVal K As LongLong, ByVal By As LongLong)
    Dim at As LongLong, s As LongLong, b As LongLong, i As LongLong, p As LongLong
    K = K + 1
    at = MemLongLong(C + C_SHIFTFROM)
    s = MemLongLong(C + C_SHIFT)
    b = MemLongLong(C + C_BLOCKS)
    If s <> 0 Then
        For i = at To K - 1
            p = b + 16 * i + 8
            MemLongLong(p) = MemLongLong(p) + s
        Next
        For i = K To at - 1
            p = b + 16 * i + 8
            MemLongLong(p) = MemLongLong(p) - s
        Next
    End If
    MemLongLong(C + C_SHIFTFROM) = K
    MemLongLong(C + C_SHIFT) = s + By
End Sub

' The block that has item number Index (from 0, below Count).
Private Function BlockOf(ByVal C As LongLong, ByVal Index As LongLong) As LongLong
    Dim lo As LongLong, hi As LongLong, k As LongLong, n As LongLong
    n = MemLongLong(C + C_BLOCKN)
    If n = 1 Then Exit Function
    ' while items were only added at the end and removed from the front, every block but the first and last is full
    k = (Index + MemLongLong(MemLongLong(MemLongLong(C + C_BLOCKS)) + B_FREE)) \ FULL
    If k < n Then
        If BlockStart(C, k) <= Index Then
            If k = n - 1 Then BlockOf = k: Exit Function
            If BlockStart(C, k + 1) > Index Then BlockOf = k: Exit Function
        End If
    End If
    hi = n - 1
    Do While lo < hi
        k = (lo + hi + 1) \ 2
        If BlockStart(C, k) <= Index Then lo = k Else hi = k - 1
    Loop
    BlockOf = lo
End Function

Private Function NodeAt(ByVal C As LongLong, ByVal Index As LongLong) As LongLong
    Dim k As LongLong
    k = BlockOf(C, Index)
    NodeAt = MemLongLong(FirstPlace(MemLongLong(MemLongLong(C + C_BLOCKS) + 16 * k)) + 8 * (Index - BlockStart(C, k)))
End Function

' Where block B has its first node.
Private Function FirstPlace(ByVal B As LongLong) As LongLong
    FirstPlace = B + B_NODES + 8 * MemLongLong(B + B_FREE)
End Function

' Where node N is in its block, from 0.
Private Function PlaceInBlock(ByVal N As LongLong) As LongLong
    Dim p As LongLong, q As LongLong
    p = FirstPlace(MemLongLong(N + N_BLOCK))
    q = p
    Do While MemLongLong(q) <> N
        q = q + 8
    Loop
    PlaceInBlock = (q - p) \ 8
End Function

' A new block after block K (-1: the first), with Room for its nodes; Start items are before it.
Private Function BlockInsert(ByVal C As LongLong, ByVal K As LongLong, ByVal Room As LongLong, ByVal Start As LongLong) As LongLong
    Dim b As LongLong, n As LongLong, list As LongLong, i As LongLong, room2 As LongLong, p As LongLong
    n = MemLongLong(C + C_BLOCKN)
    list = MemLongLong(C + C_BLOCKS)
    b = MemAlloc(B_NODES + 8 * Room)
    If n = MemLongLong(C + C_BLOCKROOM) Then
        room2 = n * 2
        If room2 = 0 Then room2 = 1
        p = SysAlloc(room2 * 16)
        If p = 0 Then MemFree b: RaiseNumber 7
        If n > 0 Then MemCopy p, list, n * 16
        MemFree list
        list = p
        MemLongLong(C + C_BLOCKS) = list
        MemLongLong(C + C_BLOCKROOM) = room2
    End If
    K = K + 1
    If K < n Then
        MemCopy list + 16 * (K + 1), list + 16 * K, (n - K) * 16
        For i = K + 1 To n
            MemLongLong(MemLongLong(list + 16 * i)) = i
        Next
    End If
    If MemLongLong(C + C_SHIFTFROM) > K Then
        MemLongLong(C + C_SHIFTFROM) = MemLongLong(C + C_SHIFTFROM) + 1
    Else
        Start = Start - MemLongLong(C + C_SHIFT)
    End If
    MemLongLong(b) = K
    MemLongLong(list + 16 * K) = b
    MemLongLong(list + 16 * K + 8) = Start
    MemLongLong(C + C_BLOCKN) = n + 1
    BlockInsert = b
End Function

' The empty block K goes.
Private Sub BlockRemove(ByVal C As LongLong, ByVal K As LongLong)
    Dim n As LongLong, list As LongLong, i As LongLong
    n = MemLongLong(C + C_BLOCKN) - 1
    list = MemLongLong(C + C_BLOCKS)
    MemFree MemLongLong(list + 16 * K)
    If K < n Then
        MemCopy list + 16 * K, list + 16 * (K + 1), (n - K) * 16
        For i = K To n - 1
            MemLongLong(MemLongLong(list + 16 * i)) = i
        Next
    End If
    If MemLongLong(C + C_SHIFTFROM) > K Then MemLongLong(C + C_SHIFTFROM) = MemLongLong(C + C_SHIFTFROM) - 1
    MemLongLong(C + C_BLOCKN) = n
    If n = 1 Then MemLongLong(C + C_FIRSTROOM) = FULL
End Sub

' Room for one more node in block K, which is not full (the first block starts small).
Private Sub BlockGrow(ByVal C As LongLong, ByVal Used As LongLong)
    Dim old As LongLong, b As LongLong, room As LongLong, i As LongLong
    If MemLongLong(C + C_BLOCKN) > 1 Then Exit Sub
    room = MemLongLong(C + C_FIRSTROOM)
    If Used < room Then Exit Sub            ' (when all places are used none is free at the front)
    old = MemLongLong(MemLongLong(C + C_BLOCKS))
    b = MemAlloc(B_NODES + 16 * room)
    MemCopy b, old, B_NODES + 8 * Used
    For i = 0 To Used - 1
        MemLongLong(MemLongLong(b + B_NODES + 8 * i) + N_BLOCK) = b
    Next
    MemLongLong(MemLongLong(C + C_BLOCKS)) = b
    MemLongLong(C + C_FIRSTROOM) = room * 2
    MemFree old
End Sub

' Node N becomes item number Index (from 0, at most Count). Out of memory (error 7) changes nothing.
Private Sub PlaceNode(ByVal C As LongLong, ByVal N As LongLong, ByVal Index As LongLong)
    Dim k As LongLong, used As LongLong, at As LongLong, b As LongLong, b2 As LongLong, i As LongLong, start As LongLong
    Dim total As LongLong, p As LongLong, free As LongLong, room As LongLong
    total = MemLongLong(C + C_COUNT)
    If total = 0 Then
        If MemLongLong(C + C_BLOCKN) = 0 Then
            b = BlockInsert(C, -1, 8, 0)
            MemLongLong(C + C_FIRSTROOM) = 8
        End If
    Else
        If Index = total Then k = MemLongLong(C + C_BLOCKN) - 1 Else k = BlockOf(C, Index)
        used = BlockUsed(C, k)
        If used = FULL Then
            If Index = total Then
                b = BlockInsert(C, k, FULL, total)
                k = k + 1
                used = 0
            Else
                ' the second half goes to a new block
                start = BlockStart(C, k)
                b = MemLongLong(MemLongLong(C + C_BLOCKS) + 16 * k)
                b2 = BlockInsert(C, k, FULL, start + FULL \ 2)
                MemCopy b2 + B_NODES, b + B_NODES + 4 * FULL, 4 * FULL
                For i = 0 To FULL \ 2 - 1
                    MemLongLong(MemLongLong(b2 + B_NODES + 8 * i) + N_BLOCK) = b2
                Next
                used = FULL \ 2
                If Index - start > FULL \ 2 Then k = k + 1
            End If
        Else
            BlockGrow C, used
        End If
    End If
    b = MemLongLong(MemLongLong(C + C_BLOCKS) + 16 * k)
    at = Index - BlockStart(C, k)
    free = MemLongLong(b + B_FREE)
    If MemLongLong(C + C_BLOCKN) = 1 Then room = MemLongLong(C + C_FIRSTROOM) Else room = FULL
    p = b + B_NODES + 8 * (free + at)
    If free > 0 And (at < used \ 2 Or free + used = room) Then
        ' the nodes before it go one place down; at the end of a block with much room all go to its start
        If at = used And free > room \ 2 Then
            MemCopy b + B_NODES, b + B_NODES + 8 * free, 8 * used
            free = 0
            p = b + B_NODES + 8 * at
        Else
            free = free - 1
            If at > 0 Then MemCopy b + B_NODES + 8 * free, b + B_NODES + 8 * free + 8, 8 * at
            p = p - 8
        End If
        MemLongLong(b + B_FREE) = free
    ElseIf at < used Then
        MemCopy p + 8, p, 8 * (used - at)
    End If
    MemLongLong(p) = N
    MemLongLong(N + N_BLOCK) = b
    MemLongLong(C + C_COUNT) = total + 1
    If k < MemLongLong(C + C_BLOCKN) - 1 Then ShiftAfter C, k, 1
End Sub

' ---------------------------------------------------------------- keys

Private Function HashOf(ByVal Key As LongLong) As LongLong
    Dim n As LongLong, i As LongLong, h As LongLong, w As LongLong
    n = StrLenB(Key)
    h = n + 1
    Do While i < n
        If n - i >= 8 Then
            w = MemLongLong(Key + i)
        Else
            w = 0
            MemCopy VarPtr(w), Key + i, n - i
        End If
        h = MulLow(h Xor w, 2862933555777941757^)
        h = h Xor ShiftRight(h, 31)
        i = i + 8
    Loop
    HashOf = MulLow(h, 3202034522624059733^)
    HashOf = HashOf Xor ShiftRight(HashOf, 29)
End Function

Private Function SameBytes(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim n As LongLong, i As LongLong
    n = StrLenB(A)
    If n <> StrLenB(B) Then Exit Function
    Do While n - i >= 8
        If MemLongLong(A + i) <> MemLongLong(B + i) Then Exit Function
        i = i + 8
    Loop
    Do While i < n
        If MemByte(A + i) <> MemByte(B + i) Then Exit Function
        i = i + 1
    Loop
    SameBytes = True
End Function

' The node with Key (as TextKey gives it), or 0.
Private Function NodeWithKey(ByVal C As LongLong, ByVal Key As LongLong, ByVal Hash As LongLong) As LongLong
    Dim n As LongLong
    If MemLongLong(C + C_KEYED) = 0 Then Exit Function
    n = MemLongLong(MemLongLong(C + C_HASH) + 8 * (Hash And (MemLongLong(C + C_HASHSIZE) - 1)))
    Do While n <> 0
        If MemLongLong(n + N_HASH) = Hash Then
            If SameBytes(MemLongLong(n + N_KEY), Key) Then Exit Do
        End If
        n = MemLongLong(n + N_CHAIN)
    Loop
    NodeWithKey = n
End Function

' The hash table gets room for one more key: twice as large when every place would have more than one on average.
Private Sub HashGrow(ByVal C As LongLong)
    Dim size As LongLong, t As LongLong, old As LongLong, k As LongLong, n As LongLong, after As LongLong, p As LongLong
    size = MemLongLong(C + C_HASHSIZE)
    If MemLongLong(C + C_KEYED) < size Then Exit Sub
    old = MemLongLong(C + C_HASH)
    If size = 0 Then t = MemAlloc(8 * 8) Else t = MemAlloc(size * 16)
    MemLongLong(C + C_HASH) = t
    MemLongLong(C + C_HASHSIZE) = IIf(size = 0, 8, size * 2)
    For k = 0 To size - 1
        n = MemLongLong(old + 8 * k)
        Do While n <> 0
            after = MemLongLong(n + N_CHAIN)
            p = t + 8 * (MemLongLong(n + N_HASH) And (size * 2 - 1))
            MemLongLong(n + N_CHAIN) = MemLongLong(p)
            MemLongLong(p) = n
            n = after
        Loop
    Next
    MemFree old
End Sub

Private Sub HashRemove(ByVal C As LongLong, ByVal N As LongLong)
    Dim p As LongLong
    p = MemLongLong(C + C_HASH) + 8 * (MemLongLong(N + N_HASH) And (MemLongLong(C + C_HASHSIZE) - 1))
    Do While MemLongLong(p) <> N
        p = MemLongLong(p) + N_CHAIN
    Loop
    MemLongLong(p) = MemLongLong(N + N_CHAIN)
    MemLongLong(C + C_KEYED) = MemLongLong(C + C_KEYED) - 1
End Sub

' The sort key of the text S, a new String, in the order the Collection's keys are in.
Private Function KeyOf(ByVal C As LongLong, ByVal S As LongLong) As LongLong
    Dim lcid As Long, order As Long
    order = MemLongLong(C + C_ORDER) - 1
    If order < 0 Then UserOrder lcid, order
    KeyOf = TextKey(S, order)
End Function

' ---------------------------------------------------------------- what an index says

' V shows a plain value (an object gives its default value, kept in Held); without one: error 13.
Private Function PlainIndex(ByVal V As LongLong, ByVal Tmp As LongLong, ByVal Held As LongLong) As LongLong
    Dim e As Long
    V = VarSeen(V, Tmp)
    PlainIndex = V
    If (MemInteger(V) And &H7FFF&) <> VT_OBJECT Then Exit Function
    On Error GoTo Failed
    VarDefault V, Held
    PlainIndex = Held
    Exit Function
Failed:
    e = ErrNumber()
    If e = 438 Or e = 450 Then RaiseNumber 13
    RaisePending
End Function

' The index or key in V: a text gives its sort key in Key (a String the caller frees) and Index 0; anything else the number.
Private Sub ReadIndex(ByVal C As LongLong, ByVal V As LongLong, ByRef Key As LongLong, ByRef Index As LongLong)
    Dim b As Box, held As Box, t As Long
    V = PlainIndex(V, VarPtr(b), VarPtr(held))
    t = MemInteger(V) And &H7FFF&
    On Error GoTo Failed
    If t = VT_STRING Then
        Key = KeyOf(C, MemLongLong(V + 8))
    ElseIf t = VT_NULL Or t = VT_ERROR Or (t >= VT_RECORD And t <> VT_LONG128) Then
        RaiseNumber 13
    Else
        Index = VarToWhole(V, 64, 0)
    End If
    VarFree VarPtr(held)
    Exit Sub
Failed:
    VarFree VarPtr(held)
    If ErrNumber() = 6 Then RaiseNumber 13
    RaisePending
End Sub

' The item the index or key V names: its node, and its number (from 0) when WantPlace. An empty Collection and an unknown
' key: error 5; a number outside 1 to Count: error 9.
Private Function FindNode(ByVal C As LongLong, ByVal V As LongLong, ByVal WantPlace As Boolean, ByRef Place As LongLong) As LongLong
    Dim key As LongLong, index As LongLong, n As LongLong
    If MemLongLong(C + C_COUNT) = 0 Then RaiseNumber 5
    ReadIndex C, V, key, index
    FindNode = NodeOfIndex(C, key, index, WantPlace, Place)
End Function

' The same for what ReadIndex gave; Key is freed.
Private Function NodeOfIndex(ByVal C As LongLong, ByVal Key As LongLong, ByVal Index As LongLong, ByVal WantPlace As Boolean, _
    ByRef Place As LongLong) As LongLong
    Dim n As LongLong
    If Key <> 0 Then
        n = NodeWithKey(C, Key, HashOf(Key))
        StrFree Key
        If n = 0 Then RaiseNumber 5
        If WantPlace Then Place = BlockStart(C, MemLongLong(MemLongLong(n + N_BLOCK))) + PlaceInBlock(n)
        NodeOfIndex = n
        Exit Function
    End If
    If MemLongLong(C + C_COUNT) = 0 Then RaiseNumber 5
    If Index < 1 Or Index > MemLongLong(C + C_COUNT) Then RaiseNumber 9
    Place = Index - 1
    NodeOfIndex = NodeAt(C, Index - 1)
End Function

' ---------------------------------------------------------------- the members

Private Function Given(ByVal V As LongLong) As Boolean
    Dim b As Box
    V = VarSeen(V, VarPtr(b))
    Given = True
    If (MemInteger(V) And &H7FFF&) = VT_ERROR Then Given = (MemLong(V + 8) <> &H80020004)
End Function

' Every argument is the address of a Variant. What is wrong is found in VB6's order: Before and After together, the key, the place.
Public Sub CollAdd(ByVal C As LongLong, ByVal Item As LongLong, ByVal KeyArg As LongLong, ByVal Before As LongLong, ByVal After As LongLong)
    Dim b As Box, held As Box, key As LongLong, hash As LongLong, hasKey As Boolean, v As LongLong
    Dim place As LongLong, n As LongLong, nxt As LongLong, prv As LongLong, p As LongLong, atKey As LongLong, atIndex As LongLong
    Dim isBefore As Boolean, isAfter As Boolean
    isBefore = Given(Before)
    isAfter = Given(After)
    If isBefore And isAfter Then RaiseNumber 5
    On Error GoTo Failed
    If Given(KeyArg) Then
        hasKey = True
        v = PlainIndex(KeyArg, VarPtr(b), VarPtr(held))
        If (MemInteger(v) And &H7FFF&) <> VT_STRING Then RaiseNumber 13
        If MemLongLong(C + C_ORDER) = 0 Then
            Dim lcid As Long, order As Long
            UserOrder lcid, order
            MemLongLong(C + C_ORDER) = order + 1
        End If
        key = KeyOf(C, MemLongLong(v + 8))
        VarFree VarPtr(held)
        hash = HashOf(key)
        If NodeWithKey(C, key, hash) <> 0 Then RaiseNumber 457
    End If
    place = MemLongLong(C + C_COUNT)
    If isBefore Or isAfter Then
        If place = 0 Then RaiseNumber 5
        ReadIndex C, IIf(isBefore, Before, After), atKey, atIndex
        ' (reading it may have run code of the program: a default value)
        If hasKey Then
            If NodeWithKey(C, key, hash) <> 0 Then
                StrFree atKey
                RaiseNumber 457
            End If
        End If
        nxt = NodeOfIndex(C, atKey, atIndex, True, place)
        If isAfter Then place = place + 1: prv = nxt: nxt = MemLongLong(prv + N_NEXT) Else prv = MemLongLong(nxt + N_PREV)
    Else
        prv = MemLongLong(C + C_LAST)
    End If
    n = NodeNew(C)
    VarCopy n, Item
    If ProjectCarried Then VarFreed n
    If hasKey Then HashGrow C
    PlaceNode C, n, place
    ' from here on nothing can fail
    MemLongLong(n + N_NEXT) = nxt
    MemLongLong(n + N_PREV) = prv
    If prv = 0 Then MemLongLong(C + C_FIRST) = n Else MemLongLong(prv + N_NEXT) = n
    If nxt = 0 Then MemLongLong(C + C_LAST) = n Else MemLongLong(nxt + N_PREV) = n
    If hasKey Then
        MemLongLong(n + N_KEY) = key
        MemLongLong(n + N_HASH) = hash
        MemLongLong(n + N_KEYED) = 1
        p = MemLongLong(C + C_HASH) + 8 * (hash And (MemLongLong(C + C_HASHSIZE) - 1))
        MemLongLong(n + N_CHAIN) = MemLongLong(p)
        MemLongLong(p) = n
        MemLongLong(C + C_KEYED) = MemLongLong(C + C_KEYED) + 1
    End If
    Exit Sub
Failed:
    VarFree VarPtr(held)
    StrFree key
    If n <> 0 Then NodeFree C, n
    RaisePending
End Sub

' The same without a key and a place (Item: the address of a Variant): the item goes before the one with the number Before, or (0) at the end.
Public Sub CollPut(ByVal C As LongLong, ByVal Item As LongLong, ByVal Before As LongLong)
    Dim n As LongLong, prv As LongLong, nxt As LongLong
    On Error GoTo Failed
    n = NodeNew(C)
    VarCopy n, Item
    If Before > 0 Then
        nxt = NodeAt(C, Before - 1)
        prv = MemLongLong(nxt + N_PREV)
        PlaceNode C, n, Before - 1
    Else
        prv = MemLongLong(C + C_LAST)
        PlaceNode C, n, MemLongLong(C + C_COUNT)
    End If
    MemLongLong(n + N_NEXT) = nxt
    MemLongLong(n + N_PREV) = prv
    If prv = 0 Then MemLongLong(C + C_FIRST) = n Else MemLongLong(prv + N_NEXT) = n
    If nxt = 0 Then MemLongLong(C + C_LAST) = n Else MemLongLong(nxt + N_PREV) = n
    Exit Sub
Failed:
    If n <> 0 Then NodeFree C, n
    RaisePending
End Sub

' The item with the number Index, copied to Out, which holds nothing.
Public Sub CollAt(ByVal C As LongLong, ByVal Index As LongLong, ByVal Out As LongLong)
    If Index < 1 Or Index > MemLongLong(C + C_COUNT) Then RaiseNumber 9
    VarCopy Out, NodeAt(C, Index - 1)
End Sub

' The item with the number Index goes.
Public Sub CollTakeOut(ByVal C As LongLong, ByVal Index As LongLong)
    If Index < 1 Or Index > MemLongLong(C + C_COUNT) Then RaiseNumber 9
    RemoveNode C, NodeAt(C, Index - 1), Index - 1
End Sub

' Out, which holds nothing, becomes a copy of the item.
Public Sub CollItem(ByVal C As LongLong, ByVal Index As LongLong, ByVal Out As LongLong)
    Dim place As LongLong
    VarCopy Out, FindNode(C, Index, False, place)
End Sub

' The item leaves the Collection first, then its value is freed (which may run a Class_Terminate that uses the Collection).
Public Sub CollRemove(ByVal C As LongLong, ByVal Index As LongLong)
    Dim n As LongLong, place As LongLong
    n = FindNode(C, Index, True, place)
    RemoveNode C, n, place
End Sub

' The node N goes, which is number Place from 0.
Private Sub RemoveNode(ByVal C As LongLong, ByVal N As LongLong, ByVal Place As LongLong)
    Dim k As LongLong, used As LongLong, p As LongLong, nxt As LongLong, prv As LongLong, e As LongLong, b As LongLong
    nxt = MemLongLong(n + N_NEXT)
    prv = MemLongLong(n + N_PREV)
    ' a For Each that would give this item next gives the one after it
    SysLockEnterAt C + C_LOCK
    e = MemLongLong(C + C_EACH)
    Do While e <> 0
        If MemLongLong(e + E_NODE) = n Then MemLongLong(e + E_NODE) = nxt
        e = MemLongLong(e + E_NEXT)
    Loop
    SysLockLeaveAt C + C_LOCK
    If prv = 0 Then MemLongLong(C + C_FIRST) = nxt Else MemLongLong(prv + N_NEXT) = nxt
    If nxt = 0 Then MemLongLong(C + C_LAST) = prv Else MemLongLong(nxt + N_PREV) = prv
    If MemLongLong(n + N_KEYED) <> 0 Then HashRemove C, n
    k = MemLongLong(MemLongLong(n + N_BLOCK))
    used = BlockUsed(C, k)
    place = place - BlockStart(C, k)
    b = MemLongLong(n + N_BLOCK)
    p = FirstPlace(b)
    If used = 1 Then
        MemLongLong(b + B_FREE) = 0
    ElseIf place < used \ 2 Then
        If place > 0 Then MemCopy p + 8, p, 8 * place
        MemLongLong(b + B_FREE) = MemLongLong(b + B_FREE) + 1
    Else
        p = p + 8 * place
        If place < used - 1 Then MemCopy p, p + 8, 8 * (used - 1 - place)
    End If
    If k < MemLongLong(C + C_BLOCKN) - 1 Then ShiftAfter C, k, -1
    MemLongLong(C + C_COUNT) = MemLongLong(C + C_COUNT) - 1
    If used = 1 And MemLongLong(C + C_BLOCKN) > 1 Then BlockRemove C, k
    NodeFree C, n
End Sub

' ---------------------------------------------------------------- For Each

' For Each over C: what keeps its place. Nothing: error 92.
Public Function EachStart(ByRef C As Collection) As CollectionEnum
    Dim e As CollectionEnum
    If C Is Nothing Then RaiseNumber 92
    Set e = New CollectionEnum
    e.Attach C
    Set EachStart = e
End Function

Public Function EachPlace(ByRef E As CollectionEnum) As LongLong
    EachPlace = E.Place
End Function

' The next item of the For Each whose place is Place, copied to Out (which holds nothing): 1, or 0 when there is none.
Public Function EachNext(ByVal Place As LongLong, ByVal Out As LongLong) As Long
    Dim n As LongLong
    n = MemLongLong(Place + E_NODE)
    If n = 0 Then
        If MemLongLong(Place + E_FOREIGN) <> 0 Then If SysComNext(MemLongLong(Place + E_FOREIGN), Out) Then EachNext = 1
        Exit Function
    End If
    VarCopy Out, n
    MemLongLong(Place + E_NODE) = MemLongLong(n + N_NEXT)
    EachNext = 1
End Function

' The Variant V becomes the next item: 1; or Empty when there is none: 0.
Public Function EachItem(ByVal Place As LongLong, ByVal V As LongLong) As Long
    Dim n As LongLong, t As Long, b As Box
    n = MemLongLong(Place + E_NODE)
    If n <> 0 Then
        MemLongLong(Place + E_NODE) = MemLongLong(n + N_NEXT)
        EachItem = 1
        If IsPlain(MemInteger(n)) And IsPlain(MemInteger(V)) Then
            MemLongLong(V) = MemLongLong(n)
            MemLongLong(V + 8) = MemLongLong(n + 8)
            Exit Function
        End If
        VarCopy VarPtr(b), n
    ElseIf MemLongLong(Place + E_FOREIGN) <> 0 Then
        If SysComNext(MemLongLong(Place + E_FOREIGN), VarPtr(b)) Then EachItem = 1
    End If
    VarMove V, VarPtr(b)
End Function

' The place of a For Each over an object of another program, whose enumerator (one count of it) it holds.
Public Function EachForeign(ByVal Enumerator As LongLong) As LongLong
    EachForeign = MemAlloc(E_SIZE)
    MemLongLong(EachForeign + E_FOREIGN) = Enumerator
End Function

Public Sub EachForeignEnd(ByVal Place As LongLong)
    ObjRelease MemLongLong(Place + E_FOREIGN)
    MemFree Place
End Sub

' A Variant of type T is its value (no text, object, array or user-defined type).
Private Function IsPlain(ByVal T As Long) As Boolean
    IsPlain = (T < VT_RECORD And T <> VT_STRING And T <> VT_OBJECT) Or T = VT_LONG128
End Function

Public Function EachEnter(ByVal C As LongLong) As LongLong
    Dim e As LongLong, first As LongLong
    e = MemAlloc(E_SIZE)
    MemLongLong(e + E_NODE) = MemLongLong(C + C_FIRST)
    SysLockEnterAt C + C_LOCK
    first = MemLongLong(C + C_EACH)
    MemLongLong(e + E_NEXT) = first
    If first <> 0 Then MemLongLong(first + E_PREV) = e
    MemLongLong(C + C_EACH) = e
    SysLockLeaveAt C + C_LOCK
    EachEnter = e
End Function

Public Sub EachLeave(ByVal C As LongLong, ByVal E As LongLong)
    Dim nxt As LongLong, prv As LongLong
    SysLockEnterAt C + C_LOCK
    nxt = MemLongLong(E + E_NEXT)
    prv = MemLongLong(E + E_PREV)
    If prv = 0 Then MemLongLong(C + C_EACH) = nxt Else MemLongLong(prv + E_NEXT) = nxt
    If nxt <> 0 Then MemLongLong(nxt + E_PREV) = prv
    SysLockLeaveAt C + C_LOCK
    MemFree E
End Sub
