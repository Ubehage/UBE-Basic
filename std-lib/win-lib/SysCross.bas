Attribute VB_Name = "SysCross"
' Objects of other programs in the arguments and results of a carried call (Carry; compiler/DESIGN.md "Forms and threads"). COM wants such an object to be used by
' the threads of its apartment only: the first thread and the library's own for windows are each one, all others share one. So such an object is sent to the
' other side as COM sends it, which gives there what may be used there: often a proxy, and the object itself when it is of there.
Option Explicit

Private Declare Function CoMarshalInterThreadInterfaceInStream Lib "ole32" (ByVal riid As LongPtr, ByVal pUnk As LongPtr, ByVal ppStm As LongPtr) As Long
Private Declare Function CoGetInterfaceAndReleaseStream Lib "ole32" (ByVal pStm As LongPtr, ByVal riid As LongPtr, ByVal ppv As LongPtr) As Long
Private Declare Function CoInitializeEx Lib "ole32" (ByVal pvReserved As LongPtr, ByVal dwCoInit As Long) As Long
Private Declare Sub CoUninitialize Lib "ole32" ()
Private Declare Function CoGetCurrentLogicalThreadId Lib "ole32" (ByVal pguid As LongPtr) As Long
Private Declare Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal lpdwProcessId As LongPtr) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpClassName As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare Function PeekMessageW Lib "user32" (ByVal lpMsg As LongPtr, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, _
    ByVal wRemoveMsg As Long) As Long
Private Declare Function DispatchMessageW Lib "user32" (ByVal lpMsg As LongPtr) As LongPtr
Private Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal bWaitAll As Long, _
    ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long
Private Declare Function CreateEventW Lib "kernel32" (ByVal lpEventAttributes As LongPtr, ByVal bManualReset As Long, ByVal bInitialState As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function SetEvent Lib "kernel32" (ByVal hEvent As LongPtr) As Long
Private Declare Function CoGetApartmentType Lib "ole32" (ByVal pAptType As LongPtr, ByVal pAptQualifier As LongPtr) As Long
Private Declare Function CoGetObjectContext Lib "ole32" (ByVal riid As LongPtr, ByVal ppv As LongPtr) As Long

Private Const IID_TAIL As LongLong = &H46000000000000C0^
Private Const RPC_E_WRONG_THREAD As Long = &H8001010E

' What is on its way, a block of its own (a call without such objects has none): how many, room for how many, where the next one that comes back is expected; then
' for each: where its address is, what the caller had there (0: it has it again), the stream it travels in, what the other side got (held by the block too), what
' it is there (0 IDispatch, 1 IUnknown, else the address of its GUID), where it was given back, whether the caller's own variable has it.
Private Const BL_COUNT As Long = 0
Private Const BL_ROOM As Long = 8
Private Const BL_NEXT As Long = 16
Private Const BL_FIRST As Long = 24
Private Const RE_SLOT As Long = 0
Private Const RE_WAS As Long = 8
Private Const RE_STREAM As Long = 16
Private Const RE_THERE As Long = 24
Private Const RE_KIND As Long = 32
Private Const RE_BACK As Long = 40
Private Const RE_SHARED As Long = 48
Private Const RE_SIZE As Long = 56

' Of an array's descriptor and a Type's info (Runtime).
Private Const AD_EKIND As Long = 32
Private Const AD_ESIZE As Long = 24
Private Const AD_INFO As Long = 40
Private Const AD_DATA As Long = 48

Private PerFormThread mCalls As LongLong               ' the hidden window where COM's calls for the windows' thread arrive
Private PerFormThread mCallsOf As Long                 ' that thread

' The parts of the program that COM tells apart ("apartments"): per one the thread that it is, 0: the one that all threads without windows share, and the
' IContextCallback through which code can be run there.
Private mParts() As LongLong
Private mPartCount As Long
Private mPartLock As LongLong
Private PerFormThread mOwn As Long                     ' 1: this thread is an apartment of its own because it has windows (HomeApart)
Private PerFormThread mBell As LongLong                ' CallDoor: the event that rings for this thread

' (Carry.CrossProc) What: CROSS_ a step of a call, for the frame At. Shape: how many arguments may be or hold such objects, then for each its place in the frame,
' its kind (CROSS_ too) and the info of its class or Type or 0, 8 bytes each (CodeGen.CrossShape). Records: where the block's address is. The result: 0, or the
' error. An object that cannot travel is an error, never handed over as it is.
' CROSS_WAIT: the windows' thread waits, and does a call of COM that has come; 1: it did.
Public Function CrossObjects(ByVal What As Long, ByVal Shape As LongLong, ByVal At As LongLong, ByVal Records As LongLong) As Long
    Dim k As LongLong, e As LongLong, b As LongLong, p As LongLong
    Select Case What
    Case CROSS_WAIT
        CrossObjects = OneCall()
    Case CROSS_TELLS
        CrossObjects = Tells(At)
    Case CROSS_NOW
        TellsNow At
    Case CROSS_CHAIN
        CrossObjects = CoGetCurrentLogicalThreadId(At)
    Case CROSS_SEND
        MemLongLong(Records) = 0
        CrossObjects = Walk(What, Shape, At, Records)
        If CrossObjects = 0 Then Exit Function
        ' (what was sent comes back, and the member that is not called does not free its arguments)
        b = MemLongLong(Records)
        If b <> 0 Then
            For k = 0 To MemLongLong(b + BL_COUNT) - 1
                p = Taken(b + BL_FIRST + RE_SIZE * k)
                If p <> 0 Then ObjRelease p
            Next
            MemFree b
            MemLongLong(Records) = 0
        End If
        Drop Shape, At
    Case CROSS_TAKE
        b = MemLongLong(Records)
        If b = 0 Then Exit Function
        For k = 0 To MemLongLong(b + BL_COUNT) - 1
            e = b + BL_FIRST + RE_SIZE * k
            p = Taken(e)
            If p <> 0 Then
                ' (held here too: else another object may get its address meanwhile)
                ObjAddRef p
                MemLongLong(e + RE_THERE) = p
                MemLongLong(MemLongLong(e + RE_SLOT)) = p
            Else
                CrossObjects = 430
                If MemLongLong(e + RE_SHARED) <> 0 Then MemLongLong(e + RE_WAS) = 0 Else MemLongLong(MemLongLong(e + RE_SLOT)) = 0
            End If
        Next
        If CrossObjects <> 0 Then Drop Shape, At
    Case CROSS_RETURN, CROSS_BACK
        CrossObjects = Walk(What, Shape, At, Records)
        LetThere MemLongLong(Records)
    Case CROSS_HAVE
        b = MemLongLong(Records)
        If b = 0 Then Exit Function
        LetThere b
        For k = 0 To MemLongLong(b + BL_COUNT) - 1
            e = b + BL_FIRST + RE_SIZE * k
            If MemLongLong(e + RE_WAS) <> 0 Then ObjRelease MemLongLong(e + RE_WAS)
            If MemLongLong(e + RE_STREAM) <> 0 Then
                p = Taken(e)
                If p = 0 Then CrossObjects = 430
                MemLongLong(MemLongLong(e + RE_SLOT)) = p
            End If
        Next
        MemFree b
        MemLongLong(Records) = 0
    Case CROSS_NEAR
        OleStart
        CrossObjects = NearOf(Shape, At, Records)
    Case CROSS_GIVE
        GiveArgs At
    Case CROSS_ARRIVE
        TakeArgs At
    Case CROSS_HOME
        HomeApart
    Case CROSS_KEEP
        If mOwn <> 0 Then KeepFree At, Shape
    Case CROSS_LEFT
        If mOwn <> 0 Then mOwn = 0: CoUninitialize
    Case CROSS_GONE
        PartGone
        OleApart
    End Select
End Function

' ---------------------------------------------------------------- an object that this thread got from another one as it is (through a variable of both)

' COM knows of this thread, or knows now that it is a part of its own.
Public Sub PartHere()
    Dim kind As Long, more As Long, who As LongLong, i As Long, id As Guid, c As LongLong, have As Boolean
    If CoGetApartmentType(VarPtr(kind), VarPtr(more)) < 0 Then Exit Sub
    If kind <> 1 Then who = SysThreadId()                                   ' (APTTYPE_MTA)
    SysLockEnter mPartLock
    For i = 0 To mPartCount - 1
        If mParts(2 * i) = who Then have = True
    Next
    SysLockLeave mPartLock
    If have Then Exit Sub
    id.Lo = &H1DA^: id.Hi = IID_TAIL                                        ' IContextCallback
    If CoGetObjectContext(VarPtr(id), VarPtr(c)) < 0 Then Exit Sub
    SysLockEnter mPartLock
    For i = 0 To mPartCount - 1
        If mParts(2 * i) = who Then have = True
    Next
    If Not have Then
        If mPartCount = 0 Then
            ReDim mParts(0 To 7)
        ElseIf 2 * mPartCount > UBound(mParts) Then
            ReDim Preserve mParts(0 To 4 * mPartCount - 1)
        End If
        ' (the shared one is the first to be asked: it never makes wait)
        i = mPartCount
        If who = 0 And i > 0 Then mParts(2 * i) = mParts(0): mParts(2 * i + 1) = mParts(1): i = 0
        mParts(2 * i) = who
        mParts(2 * i + 1) = c
        mPartCount = mPartCount + 1
    End If
    SysLockLeave mPartLock
    If have Then ObjRelease c Else ProxiesHere                              ' (COM wants what makes the proxies from each part)
End Sub

' This thread has windows, and uses COM. While it waits for a call to another program, that one's events and calls come to it, and nobody else can do them when they use its
' windows: so it must be an apartment of its own, whose calls come through its queue also in that wait. What it got before stays in the free apartment, and is used from here as
' every other object of another thread is (NearOf); what it gets from now on is its own, as VB6's threads have it. Only threads that CallNew started: others have been told to COM by who made them.
Public Sub HomeApart()
    If mOwn <> 0 Then PartHere: Exit Sub
    If (MemLong(ThreadBlock + TB_COM) And 2) <> 0 Or MemLong(ThreadBlock + TB_FOREIGN) <> 0 Then Exit Sub
    FreeReady
    OleApart
    ' (Windows may have made it one already, for its first window: it is counted once more then)
    If CoInitializeEx(0, 2) < 0 Then Exit Sub
    mOwn = 1
    If ServeObjects = 0 Then WaitsReady
    PartHere
End Sub

' KeepFree needs the free apartment among the parts. A thread that is none of it cannot enter it any more: another one does, for a moment.
Private Sub FreeReady()
    Dim known As Boolean, told As Long
    On Error GoTo Failed
    SysLockEnter mPartLock
    If mPartCount > 0 Then known = (mParts(0) = 0)
    SysLockLeave mPartLock
    If known Then Exit Sub
    CallNew FreeHere(VarPtr(told))
    SysWaitWhile VarPtr(told), 0, -1
Failed:
End Sub

Public Sub FreeHere(ByVal Told As LongLong)
    OleStart
    AtomicExchange MemLong(Told), 1
    SysWakeAll Told
End Sub

' The object of another program at At, which this thread stores where others can get at it, as the interface Iid: it gets the one of the free apartment for it. That one needs
' nothing of this thread: others can use it while this one computes, and after its end. (What stays in variables of a procedure is the thread's own: its calls are the short way.)
Private Sub KeepFree(ByVal At As LongLong, ByVal Iid As LongLong)
    Dim g As Guid, q As LongLong, c As LongLong, id As Guid, job(0 To 3) As LongLong, data(0 To 1) As LongLong, hr As Long
    g.Lo = &H13D^: g.Hi = IID_TAIL                                          ' IClientSecurity, as in GiveArgs
    If ComCall(MemLongLong(At), 0, VarPtr(g), VarPtr(q)) < 0 Then Exit Sub
    ObjRelease q
    SysLockEnter mPartLock
    If mPartCount > 0 Then If mParts(0) = 0 Then c = mParts(1): ObjAddRef c
    SysLockLeave mPartLock
    If c = 0 Then Exit Sub
    job(1) = Iid
    data(1) = VarPtr(job(0))
    id.Lo = &HFC423E4E0A299774^: id.Hi = &H57CA05E1CE729D1D^                ' ICallbackWithNoReentrancyToApplicationSTA
    ' (the second time with what makes the proxies)
    For job(3) = 1 To 2
        If job(2) = 0 Then
            If CoMarshalInterThreadInterfaceInStream(Iid, MemLongLong(At), VarPtr(job(0))) < 0 Then Exit For
            hr = ComCall(c, 3, AddressOf TakeThere, VarPtr(data(0)), VarPtr(id), 5, 0)
        End If
    Next
    If job(2) <> 0 Then ObjRelease MemLongLong(At): MemLongLong(At) = job(2)
    ObjRelease c
End Sub

' Runs in the free apartment. Data: a ComCallData with the address of KeepFree's job: the stream, the interface, the object that comes out, which attempt it is.
' COM finds what ProxiesHere gave this apartment only while a thread is there that has told COM of itself, and every one of them may have left since.
Public Function TakeThere(ByVal Data As LongLong) As Long
    Dim job As LongLong, told As Boolean
    job = MemLongLong(Data + 8)
    If MemLongLong(job + 24) = 2 Then told = (CoInitializeEx(0, 0) >= 0): ProxiesHere
    If CoGetInterfaceAndReleaseStream(MemLongLong(job), MemLongLong(job + 8), job + 16) < 0 Then MemLongLong(job + 16) = 0
    If told Then CoUninitialize
End Function

Private Sub PartGone()
    Dim i As Long, c As LongLong
    SysLockEnter mPartLock
    For i = 0 To mPartCount - 1
        If mParts(2 * i) = SysThreadId() Then
            c = mParts(2 * i + 1)
            mPartCount = mPartCount - 1
            mParts(2 * i) = mParts(2 * mPartCount)
            mParts(2 * i + 1) = mParts(2 * mPartCount + 1)
            Exit For
        End If
    Next
    SysLockLeave mPartLock
    If c <> 0 Then ObjRelease c
End Sub

' The interface Iid of the object P, which COM refused to this thread, as one that it may use, counted, to Out. Each part is asked whether the object is its; that one
' sends it here. A thread with windows, and the first one, can answer only while it waits or takes messages.
Private Function NearOf(ByVal P As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim kind As Long, more As Long, mine As LongLong, asked() As LongLong, n As Long, i As Long, id As Guid, job(0 To 3) As LongLong, data(0 To 1) As LongLong, hr As Long
    MemLongLong(Out) = 0
    NearOf = RPC_E_WRONG_THREAD
    If CoGetApartmentType(VarPtr(kind), VarPtr(more)) < 0 Then Exit Function
    If kind <> 1 Then mine = SysThreadId()
    SysLockEnter mPartLock
    n = mPartCount
    If n > 0 Then asked = mParts
    For i = 0 To n - 1
        ObjAddRef asked(2 * i + 1)
    Next
    SysLockLeave mPartLock
    id.Lo = &HFC423E4E0A299774^: id.Hi = &H57CA05E1CE729D1D^                ' ICallbackWithNoReentrancyToApplicationSTA
    job(0) = P: job(1) = Iid
    data(1) = VarPtr(job(0))
    For i = 0 To n - 1
        If asked(2 * i) <> mine And NearOf = RPC_E_WRONG_THREAD Then
            job(2) = 0
            MemLong(VarPtr(job(3))) = RPC_E_WRONG_THREAD
            hr = ComCall(asked(2 * i + 1), 3, AddressOf SendFrom, VarPtr(data(0)), VarPtr(id), 5, 0)
            If hr >= 0 Then NearOf = MemLong(VarPtr(job(3)))
            If job(2) <> 0 Then NearOf = CoGetInterfaceAndReleaseStream(job(2), Iid, Out)
        End If
        ObjRelease asked(2 * i + 1)
    Next
    If NearOf < 0 Then MemLongLong(Out) = 0
End Function

' Runs in the part that is asked. Data: a ComCallData with the address of NearOf's job: the object, its interface, the stream that it goes in, the HRESULT.
Public Function SendFrom(ByVal Data As LongLong) As Long
    Dim job As LongLong, q As LongLong, hr As Long
    job = MemLongLong(Data + 8)
    hr = ComCall(MemLongLong(job), 0, MemLongLong(job + 8), VarPtr(q))
    If hr >= 0 Then
        ObjRelease q
        hr = CoMarshalInterThreadInterfaceInStream(MemLongLong(job + 8), MemLongLong(job), job + 16)
        If hr < 0 Then MemLongLong(job + 16) = 0
    End If
    MemLong(job + 24) = hr
End Function

' The Variants at the end of the block for a new thread (Runtime.ThreadArgs: how many at +8, the first at +32). An object of another program goes as COM sends it, so that the thread need not
' ask for it; the Variant has the stream then, and 1 or 2 at +4. One of a class of a type library has 1 at +2 and the class's info at +16 (CodeGen.NoteInterface).
Private Sub GiveArgs(ByVal Block As LongLong)
    Dim k As LongLong, v As LongLong, p As LongLong, q As LongLong, g As Guid, kind As LongLong, stream As LongLong, iid As LongLong
    For k = 0 To MemLongLong(Block + 8) - 1
        v = Block + 32 + 24 * k
        p = 0
        If MemInteger(v) = 9 Then p = MemLongLong(v + 8)
        If p <> 0 Then
            If ObjForeign(p) Then
                g.Lo = &H13D^: g.Hi = IID_TAIL                              ' IClientSecurity: only what stands for an object of elsewhere has it
                If ComCall(p, 0, VarPtr(g), VarPtr(q)) >= 0 Then
                    ObjRelease q
                    iid = 0
                    If MemInteger(v + 2) = 1 Then iid = IidOf(MemLongLong(v + 16))
                    stream = Sent(p, iid, kind)
                    If stream <> 0 Then
                        ObjRelease p
                        MemLongLong(v + 8) = stream
                        MemInteger(v + 4) = IIf(kind = 1, 2, 1)
                    End If
                End If
            End If
        End If
    Next
End Sub

Private Sub TakeArgs(ByVal Block As LongLong)
    Dim k As LongLong, v As LongLong, e(0 To 6) As LongLong
    For k = 0 To MemLongLong(Block + 8) - 1
        v = Block + 32 + 24 * k
        If MemInteger(v) = 9 And MemInteger(v + 4) <> 0 Then
            e(RE_STREAM \ 8) = MemLongLong(v + 8)
            e(RE_KIND \ 8) = 0
            If MemInteger(v + 2) = 1 Then e(RE_KIND \ 8) = IidOf(MemLongLong(v + 16))
            If MemInteger(v + 4) = 2 Then e(RE_KIND \ 8) = 1
            MemInteger(v + 4) = 0
            MemLongLong(v + 8) = Taken(VarPtr(e(0)))
        End If
    Next
End Sub

' The door (Carry.ComDoor) of the program's first thread while no thread has windows: it waits for what rings, and does COM's calls meanwhile.
Public Function CallDoor(ByVal What As Long, ByVal Milliseconds As Long) As Long
    Dim msg(0 To 5) As LongLong, k As Long, r As LongLong
    Select Case What
    Case DOOR_OPEN
        If mBell = 0 Then mBell = CreateEventW(0, 0, 0, 0)
    Case DOOR_RING
        k = SetEvent(MemLongLong(VarPtr(mBell) + RingBlock - ThreadBlock))
    Case DOOR_WAIT
        If OneCall() <> 0 Then Exit Function
        If Milliseconds < 0 Or Milliseconds > 1000 Then Milliseconds = 1000
        k = MsgWaitForMultipleObjects(1, VarPtr(mBell), 0, Milliseconds, &H48)                  ' QS_POSTMESSAGE, QS_SENDMESSAGE
    Case DOOR_NEXT
        If PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) <> 0 Then
            r = DispatchMessageW(VarPtr(msg(0)))
        Else
            k = MsgWaitForMultipleObjects(1, VarPtr(mBell), 0, Milliseconds, &H4FF)             ' QS_ALLINPUT
        End If
    End Select
End Function

' The other side no longer holds what it got.
Private Sub LetThere(ByVal B As LongLong)
    Dim k As LongLong, e As LongLong
    If B = 0 Then Exit Sub
    For k = 0 To MemLongLong(B + BL_COUNT) - 1
        e = B + BL_FIRST + RE_SIZE * k
        If MemLongLong(e + RE_THERE) <> 0 Then ObjRelease MemLongLong(e + RE_THERE): MemLongLong(e + RE_THERE) = 0
    Next
End Sub

' The step What for all arguments. When a call ends, only what the caller sees counts, and the result only when there is one.
Private Function Walk(ByVal What As Long, ByVal Shape As LongLong, ByVal At As LongLong, ByVal Records As LongLong) As Long
    Dim k As LongLong, s As LongLong, kind As Long, info As LongLong, r As Long, shared As Boolean, skip As Long, only As Long
    skip = CROSS_TEXT
    If What <> CROSS_RETURN Then skip = skip Or CROSS_RESULT
    If What <> CROSS_SEND Then only = CROSS_REF Or CROSS_RESULT
    For k = 0 To MemLongLong(Shape) - 1
        s = At + MemLongLong(Shape + 8 + 24 * k)
        kind = MemLongLong(Shape + 16 + 24 * k)
        info = MemLongLong(Shape + 24 + 24 * k)
        If (kind And skip) = 0 And (only = 0 Or (kind And only) <> 0) Then
            shared = (kind And (CROSS_REF Or CROSS_RESULT)) <> 0
            ' (where the object's address is: in the frame itself, or where the frame says)
            If shared Or (kind And CROSS_VARIANT) <> 0 Then s = MemLongLong(s)
            If s <> 0 Then
                If (kind And CROSS_ARRAY) <> 0 Then
                    r = OfArray(What, MemLongLong(s), shared, Records)
                ElseIf (kind And CROSS_VARIANT) <> 0 Then
                    r = OfVariant(What, s, shared, Records)
                ElseIf (kind And CROSS_RECORD) <> 0 Then
                    r = OfRecord(What, s, info, shared, Records)
                Else
                    r = OfObject(What, s, info, shared, Records)
                End If
                If r <> 0 Then Walk = r: If What = CROSS_SEND Then Exit Function
            End If
        End If
    Next
End Function

' The arguments that would belong to the member, which is not called, are freed.
Private Sub Drop(ByVal Shape As LongLong, ByVal At As LongLong)
    Dim k As LongLong, s As LongLong, kind As Long
    For k = 0 To MemLongLong(Shape) - 1
        s = At + MemLongLong(Shape + 8 + 24 * k)
        kind = MemLongLong(Shape + 16 + 24 * k)
        If kind = CROSS_VARIANT Then
            VarFree MemLongLong(s)
        ElseIf kind = CROSS_TEXT Then
            StrFree MemLongLong(s)
        ElseIf kind = CROSS_VALUE Then
            If MemLongLong(s) <> 0 Then ObjRelease MemLongLong(s)
        End If
    Next
End Sub

' The Variant at V. A reference to a variable is only in an argument by reference.
Private Function OfVariant(ByVal What As Long, ByVal V As LongLong, ByVal Shared As Boolean, ByVal Records As LongLong) As Long
    Dim w As Long, at As LongLong
    w = MemInteger(V)
    at = MemLongLong(V + 8)
    If (w And &H2000&) <> 0 Then
        If (w And &H4000&) <> 0 Then at = MemLongLong(at): Shared = True
        OfVariant = OfArray(What, at, Shared, Records)
        Exit Function
    End If
    Select Case w
    Case 9, 13: OfVariant = OfObject(What, V + 8, 0, Shared, Records)
    Case &H4009&, &H400D&: OfVariant = OfObject(What, at, MemLongLong(V + 16), True, Records)
    Case &H400C&: OfVariant = OfVariant(What, at, True, Records)
    Case 36: If at <> 0 Then OfVariant = OfRecord(What, at, MemLongLong(V + 16), Shared, Records)
    Case &H4024&: OfVariant = OfRecord(What, at, MemLongLong(V + 16), True, Records)
    End Select
End Function

' The array with the descriptor D.
Private Function OfArray(ByVal What As Long, ByVal D As LongLong, ByVal Shared As Boolean, ByVal Records As LongLong) As Long
    Dim k As LongLong, n As LongLong, at As LongLong, kind As LongLong, info As LongLong, r As Long
    If D = 0 Then Exit Function
    kind = MemLongLong(D + AD_EKIND)
    If kind <> 2 And kind <> 3 And kind <> 5 Then Exit Function
    info = MemLongLong(D + AD_INFO)
    at = MemLongLong(D + AD_DATA)
    If at = 0 Then Exit Function
    n = ArrTotal(D)
    For k = 1 To n
        If kind = 2 Then
            r = OfObject(What, at, info, Shared, Records)
        ElseIf kind = 5 Then
            r = OfVariant(What, at, Shared, Records)
        Else
            r = OfRecord(What, at, info, Shared, Records)
        End If
        If r <> 0 Then OfArray = r: If What = CROSS_SEND Then Exit Function
        at = at + MemLongLong(D + AD_ESIZE)
    Next
End Function

' The Type at P, described by Info (Runtime "user-defined types"; for an object the info of its class, when that is of a type library).
Private Function OfRecord(ByVal What As Long, ByVal P As LongLong, ByVal Info As LongLong, ByVal Shared As Boolean, ByVal Records As LongLong) As Long
    Dim k As LongLong, j As LongLong, e As LongLong, at As LongLong, r As Long
    For k = 0 To MemLongLong(Info + 8) - 1
        e = Info + 32 + 40 * k
        at = P + MemLongLong(e)
        For j = 1 To MemLongLong(e + 16)
            r = 0
            Select Case MemLong(e + 8)
            Case 2: r = OfObject(What, at, MemLongLong(e + 32), Shared, Records)
            Case 3: r = OfRecord(What, at, MemLongLong(e + 32), Shared, Records)
            Case 4: r = OfArray(What, MemLongLong(at), Shared, Records)
            Case 5: r = OfVariant(What, at, Shared, Records)
            End Select
            If r <> 0 Then OfRecord = r: If What = CROSS_SEND Then Exit Function
            at = at + MemLongLong(e + 24)
        Next
    Next
End Function

' The object whose address is at S. Info: its variable's class, or 0.
Private Function OfObject(ByVal What As Long, ByVal S As LongLong, ByVal Info As LongLong, ByVal Shared As Boolean, ByVal Records As LongLong) As Long
    Dim p As LongLong, b As LongLong, e As LongLong, k As LongLong, n As LongLong, found As LongLong, stream As LongLong, kind As LongLong, iid As LongLong
    p = MemLongLong(S)
    If p = 0 Then Exit Function
    If Not ObjForeign(p) Then Exit Function
    b = MemLongLong(Records)
    If b <> 0 Then n = MemLongLong(b + BL_COUNT)
    iid = IidOf(Info)
    If What = CROSS_SEND Then
        ' (the same variable twice goes once)
        If Shared Then
            For k = 0 To n - 1
                If MemLongLong(b + BL_FIRST + RE_SIZE * k + RE_SLOT) = S Then Exit Function
            Next
        End If
        stream = Sent(p, iid, kind)
        If stream = 0 Then OfObject = 430: Exit Function
        e = Another(Records)
        MemLongLong(e + RE_WAS) = p
    Else
        If n > 0 Then
            e = b + BL_FIRST + RE_SIZE * MemLongLong(b + BL_NEXT)
            If MemLongLong(b + BL_NEXT) < n Then If MemLongLong(e + RE_SLOT) = S Then If Fits(e, p, iid) Then found = e
            If found = 0 Then
                For k = 0 To n - 1
                    e = b + BL_FIRST + RE_SIZE * k
                    If MemLongLong(e + RE_BACK) = S Then Exit Function
                    If found = 0 Then If Fits(e, p, iid) Then found = e
                Next
            End If
        End If
        If found <> 0 Then
            ' (it is one that the caller sent: that has its own again)
            ObjRelease p
            MemLongLong(S) = MemLongLong(found + RE_WAS)
            MemLongLong(found + RE_WAS) = 0
            MemLongLong(found + RE_BACK) = S
            MemLongLong(b + BL_NEXT) = (found - b - BL_FIRST) \ RE_SIZE + 1
            Exit Function
        End If
        stream = Sent(p, iid, kind)
        ObjRelease p
        MemLongLong(S) = 0
        If stream = 0 Then OfObject = 430: Exit Function
        e = Another(Records)
    End If
    MemLongLong(e + RE_SLOT) = S
    MemLongLong(e + RE_STREAM) = stream
    MemLongLong(e + RE_KIND) = kind
    If Shared Then MemLongLong(e + RE_SHARED) = 1
End Function

' The record E is of P, seen through the interface Iid, and not given back yet.
Private Function Fits(ByVal E As LongLong, ByVal P As LongLong, ByVal Iid As LongLong) As Boolean
    Dim kind As LongLong
    If MemLongLong(E + RE_THERE) <> P Or MemLongLong(E + RE_WAS) = 0 Then Exit Function
    kind = MemLongLong(E + RE_KIND)
    If Iid = 0 Or kind < 2 Then Fits = (Iid = 0 And kind < 2): Exit Function
    Fits = MemLongLong(kind) = MemLongLong(Iid) And MemLongLong(kind + 8) = MemLongLong(Iid + 8)
End Function

' A new record, all 0.
Private Function Another(ByVal Records As LongLong) As LongLong
    Dim b As LongLong, n As LongLong, room As LongLong, more As LongLong
    b = MemLongLong(Records)
    If b <> 0 Then n = MemLongLong(b + BL_COUNT): room = MemLongLong(b + BL_ROOM)
    If n = room Then
        room = 2 * room + 8
        more = MemAlloc(BL_FIRST + RE_SIZE * room)
        MemZero more, BL_FIRST + RE_SIZE * room
        If b <> 0 Then MemCopy more, b, BL_FIRST + RE_SIZE * n: MemFree b
        MemLongLong(more + BL_ROOM) = room
        MemLongLong(Records) = more
        b = more
    End If
    MemLongLong(b + BL_COUNT) = n + 1
    Another = b + BL_FIRST + RE_SIZE * n
End Function

' The GUID of the interface that a variable with the class info Info holds, when the class is of a type library; else 0.
Private Function IidOf(ByVal Info As LongLong) As LongLong
    If Info = 0 Then Exit Function
    If MemLongLong(Info + 8) <> -2 And MemLongLong(Info + 8) <> -3 Then Exit Function
    If MemLongLong(Info + 64) <> 0 Or MemLongLong(Info + 72) <> 0 Then IidOf = Info + 64
End Function

' The stream in which P goes to another apartment, as Kind; 0: it cannot. With an interface of its own it can when COM knows how to carry that: its type library
' is registered, or the object does it itself.
Private Function Sent(ByVal P As LongLong, ByVal Iid As LongLong, ByRef Kind As LongLong) As LongLong
    Dim id As Guid
    OleStart
    Kind = Iid
    If Iid <> 0 Then
        If CoMarshalInterThreadInterfaceInStream(Iid, P, VarPtr(Sent)) < 0 Then Sent = 0
        Exit Function
    End If
    id.Lo = &H20400: id.Hi = IID_TAIL                                       ' IDispatch
    If CoMarshalInterThreadInterfaceInStream(VarPtr(id), P, VarPtr(Sent)) >= 0 Then Exit Function
    Kind = 1
    id.Lo = 0
    If CoMarshalInterThreadInterfaceInStream(VarPtr(id), P, VarPtr(Sent)) < 0 Then Sent = 0
End Function

' What the stream of record E brings; 0: nothing.
Private Function Taken(ByVal E As LongLong) As LongLong
    Dim id As Guid, iid As LongLong, stream As LongLong
    OleStart
    stream = MemLongLong(E + RE_STREAM)
    MemLongLong(E + RE_STREAM) = 0
    If stream = 0 Then Exit Function
    iid = MemLongLong(E + RE_KIND)
    If iid < 2 Then
        If iid = 0 Then id.Lo = &H20400
        id.Hi = IID_TAIL
        iid = VarPtr(id)
    End If
    If CoGetInterfaceAndReleaseStream(stream, iid, VarPtr(Taken)) < 0 Then Taken = 0
End Function

' The window through which ADO tells a thread of what others did with its Recordset.
Private Function Tells(ByVal hWnd As LongLong) As Long
    Dim s As String, n As Long
    s = Space$(40)
    n = GetClassNameW(hWnd, StrPtr(s), 40)
    If LCase$(Left$(s, 3)) = "ado" Then Tells = 1
End Function

' What waits there for this thread is told.
Private Sub TellsNow(ByVal Flag As LongLong)
    Dim h As LongLong, at As LongLong, msg(0 To 5) As LongLong, r As LongLong, name As String
    name = "ADODB.AsyncEventMessenger"
    at = -3                                                                 ' HWND_MESSAGE, then the others
    Do
        h = FindWindowExW(at, h, StrPtr(name), 0)
        If h = 0 Then
            If at = 0 Then Exit Do
            at = 0
        ElseIf GetWindowThreadProcessId(h, 0) = SysThreadId() Then
            Do While PeekMessageW(VarPtr(msg(0)), h, 0, 0, 1) <> 0
                If MemLong(VarPtr(msg(1))) = 18 Then Exit Do
                MemInteger(Flag) = -1
                r = DispatchMessageW(VarPtr(msg(0)))
                MemInteger(Flag) = 0
            Loop
        End If
    Loop
End Sub

' A call of COM for this thread is done, when one waits.
Private Function OneCall() As Long
    Dim h As LongLong, msg(0 To 5) As LongLong, r As LongLong, name As String
    If mCallsOf <> SysThreadId() Or mCalls = 0 Then
        mCalls = 0
        mCallsOf = SysThreadId()
        name = "OleMainThreadWndClass"
        Do
            h = FindWindowExW(-3, h, StrPtr(name), 0)                       ' HWND_MESSAGE
            If h = 0 Then Exit Function
        Loop Until GetWindowThreadProcessId(h, 0) = mCallsOf
        mCalls = h
    End If
    If PeekMessageW(VarPtr(msg(0)), mCalls, 0, 0, 1) = 0 Then Exit Function
    If MemLong(VarPtr(msg(1))) = 18 Then Exit Function
    r = DispatchMessageW(VarPtr(msg(0)))
    OneCall = 1
End Function
