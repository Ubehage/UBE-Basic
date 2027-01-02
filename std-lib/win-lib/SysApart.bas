Attribute VB_Name = "SysApart"
' An ActiveX EXE whose objects are on several threads (ThreadPerObject=, MaxNumberOfThreads=; compiler/DESIGN.md "ActiveX EXE"). Each of these
' threads is an apartment of COM with its own copy of the program's module variables, runs Sub Main before its first object, and has class
' factories of its own. The program's first thread is one of the pool. Who wants an object calls the factory of the thread whose turn it
' is: so COM does the waiting, and carries the object and the error.
Option Explicit

Private Declare Function CoInitializeEx Lib "ole32" (ByVal pvReserved As LongPtr, ByVal dwCoInit As Long) As Long
Private Declare Sub CoUninitialize Lib "ole32" ()
Private Declare Function CoCreateInstance Lib "ole32" (ByVal rclsid As LongPtr, ByVal pUnkOuter As LongPtr, ByVal dwClsContext As Long, _
    ByVal riid As LongPtr, ByVal ppv As LongPtr) As Long
Private Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal bWaitAll As Long, _
    ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long
Private Declare Function PostThreadMessageW Lib "user32" (ByVal idThread As Long, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long

Private Const IID_TAIL As LongLong = &H46000000000000C0^
Private Const ALL_INPUT As Long = &H4FF                 ' QS_ALLINPUT

' A thread's record: +0 its id, +4 0 until its factories are there, then 1, or 2 when that failed, +8 1: it shall end, +12 1: who had it started needs this record no more, +16 per class the
' number by which COM's table for all threads knows its factory, 0: it has none.
Private Most As Long                       ' -1: a thread for each object, else how many threads there are at most
Private Books As LongLong                  ' that table (IGlobalInterfaceTable), which every thread may use
Private Pool() As LongLong                 ' the records of the threads, 0: not started yet; number 0 is the program's first
Private Turn As Long                       ' whose turn it is
Private TurnLock As LongLong
Private Alive As LongLong                  ' how many threads were started here and have not ended

' Before Main, on the program's first thread.
Public Sub ApartsReady(ByVal Threads As Long)
    Dim id As Guid, g As Guid
    id.Lo = &H323^: id.Hi = IID_TAIL                    ' CLSID_StdGlobalInterfaceTable
    g.Lo = &H146^: g.Hi = IID_TAIL
    If CoCreateInstance(VarPtr(id), 0, 1, VarPtr(g), VarPtr(Books)) < 0 Then Exit Sub
    Most = Threads
    If Most > 0 Then
        ReDim Pool(0 To Most - 1)
        Pool(0) = MemAlloc(16 + 4 * ServeCount())
        MemLong(Pool(0)) = SysThreadId()
        Opened Pool(0), -1
        ' (as the first new thread is the first to get an object)
        Turn = 1
    End If
    ServeMainRan
    WakeThread = AddressOf WakeOne
    ServeApart = AddressOf ApartMake
    ServeOwn = AddressOf ApartOwn
End Sub

' The factories of this thread go into the table: that of class number K, or of all (-1).
Private Sub Opened(ByVal Room As LongLong, ByVal K As Long)
    Dim i As Long, f As LongLong, g As Guid, state As Long
    g.Lo = 1: g.Hi = IID_TAIL                           ' IClassFactory
    state = 1
    For i = 0 To ServeCount() - 1
        If K < 0 Or K = i Then
            f = ServeFactory(i)
            If f <> 0 Then
                If ComCall(Books, 3, f, VarPtr(g), Room + 16 + 4 * i) < 0 Then MemLong(Room + 16 + 4 * i) = 0: state = 2
                ObjRelease f
            End If
        End If
    Next
    AtomicExchange MemLong(Room + 4), state
    SysWakeAll Room + 4
End Sub

Private Sub Closed(ByVal Room As LongLong)
    Dim i As Long, hr As Long
    For i = 0 To ServeCount() - 1
        If MemLong(Room + 16 + 4 * i) <> 0 Then hr = ComCall(Books, 4, MemLong(Room + 16 + 4 * i))
        MemLong(Room + 16 + 4 * i) = 0
    Next
End Sub

' A new thread with factories for class number K, or for all (-1). 0: that failed.
Private Function Started(ByVal K As Long) As LongLong
    Dim room As LongLong
    On Error GoTo Failed
    room = MemAlloc(16 + 4 * ServeCount())
    AtomicAdd Alive, 1
    CallNew ApartRun(room, K)
    SysWaitWhile room + 4, 0, -1
    If MemLong(room + 4) = 1 Then Started = room Else Leave room, 8
    Exit Function
Failed:
    AtomicAdd Alive, -1
    MemFree room
End Function

' The thread of this record is told by the mark at At (8: it shall end, 12: its object was given), and may be gone after that.
Private Sub Leave(ByVal Room As LongLong, ByVal At As Long)
    Dim id As Long, rc As Long
    id = MemLong(Room)
    AtomicExchange MemLong(Room + At), 1
    rc = PostThreadMessageW(id, 0, 0, 0)
End Sub

' What such a thread does. It ends when nobody holds an object of it any more and it has no form (one for each object), or when the program ends
' (the pool).
Public Sub ApartRun(ByVal Room As LongLong, ByVal K As Long)
    Dim hr As Long
    MemLong(Room) = SysThreadId()
    hr = CoInitializeEx(0, 2)
    MemLong(ThreadBlock + TB_COM) = 1
    WaitsReady
    ' (an apartment of its own already, which it leaves itself)
    If ProjectCarried Then CarryWindows = 1: PartHere Else ProxiesHere
    ' (the thread has a queue of messages from here on: Leave)
    hr = MsgWaitForMultipleObjects(0, 0, 0, 0, ALL_INPUT)
    Opened Room, K
    Do
        SysDoEvents
        If AtomicAdd(MemLong(Room + 8), 0) <> 0 Then Exit Do
        If K >= 0 And AtomicAdd(MemLong(Room + 12), 0) <> 0 And AtomicAdd(HeldHere, 0) = 0 Then If FormsHere() < 2 Then Exit Do
        hr = MsgWaitForMultipleObjects(0, 0, 0, -1, ALL_INPUT)
    Loop
    Closed Room
    If ProjectCarried Then CarryLeave
    ThreadVarsDone
    If FormsHere() = 1 Then hr = ComCall(GuiAtEnd, -1, 0, 0)
    CoUninitialize
    MemFree Room
    AtomicAdd Alive, -1
    OfferWake
End Sub

Private Function WakeOne(ByVal Id As Long) As Long
    WakeOne = PostThreadMessageW(Id, 0, 0, 0)
End Function

' 0: this thread has no forms; else how many are loaded, and 1.
Private Function FormsHere() As Long
    If FormLoop <> 0 Then FormsHere = ComCall(FormLoop, -1, -2, 0, 0)
End Function

' (Runtime.ServeApart) An object of class number K on the thread whose turn it is.
Public Function ApartMake(ByVal K As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim room As LongLong, i As Long, f As LongLong, g As Guid
    ApartMake = &H8007000E                              ' E_OUTOFMEMORY
    If Most < 0 Then
        room = Started(K)
    Else
        SysLockEnterAt VarPtr(TurnLock)
        i = Turn
        Turn = (Turn + 1) Mod Most
        If Pool(i) = 0 Then Pool(i) = Started(-1)
        room = Pool(i)
        SysLockLeaveAt VarPtr(TurnLock)
    End If
    If room = 0 Then Exit Function
    If MemLong(room) = SysThreadId() Then
        f = ServeFactory(K)
        If f = 0 Then Exit Function
    Else
        g.Lo = 1: g.Hi = IID_TAIL
        ApartMake = ComCall(Books, 5, MemLong(room + 16 + 4 * K), VarPtr(g), VarPtr(f))
    End If
    If f <> 0 Then
        ApartMake = ComCall(f, 3, 0, Iid, Out)
        ObjRelease f
    End If
    If Most < 0 Then Leave room, IIf(ApartMake < 0, 8, 12)
End Function

' (Runtime.ServeOwn) An object of the class called Name, at Out (0: only asks). 1: there is no such class to make.
Public Function ApartOwn(ByVal Name As LongLong, ByVal Out As LongLong) As Long
    Dim k As Long, g As Guid
    k = ServeNumber(StrTake(StrCopy(Name)))
    If k < 0 Then ApartOwn = 1: Exit Function
    If Out = 0 Then Exit Function
    g.Hi = IID_TAIL
    ApartOwn = ApartMake(k, VarPtr(g), Out)
End Function

' The program ends: so do the threads. They may let go objects of this one meanwhile, which must take that.
Public Sub ApartsEnd()
    Dim i As Long, hr As Long
    For i = 1 To Most - 1
        If Pool(i) <> 0 Then Leave Pool(i), 8
    Next
    Do While AtomicAdd(Alive, 0) > 0
        SysDoEvents
        hr = MsgWaitForMultipleObjects(0, 0, 0, 10, ALL_INPUT)
    Loop
    If Most > 0 Then Closed Pool(0)
End Sub
