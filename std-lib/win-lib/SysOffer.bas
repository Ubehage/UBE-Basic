Attribute VB_Name = "SysOffer"
' An ActiveX EXE (compiler/DESIGN.md "ActiveX EXE"): a program whose objects other programs use. It tells Windows of its classes when Main is
' done, and runs on as long as another program holds an object of it or a form is loaded.
Option Explicit

Private Declare Function CoRegisterClassObject Lib "ole32" (ByVal rclsid As LongPtr, ByVal pUnk As LongPtr, ByVal dwClsContext As Long, _
    ByVal flags As Long, ByVal lpdwRegister As LongPtr) As Long
Private Declare Function CoRevokeClassObject Lib "ole32" (ByVal dwRegister As Long) As Long
Private Declare Function CoResumeClassObjects Lib "ole32" () As Long
Private Declare Function CoSuspendClassObjects Lib "ole32" () As Long
Private Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal bWaitAll As Long, _
    ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long

Private Const IID_TAIL As LongLong = &H46000000000000C0^
Private Const FIRST_WAIT As LongLong = 120000       ' how long a program that Windows started for an object waits for somebody to fetch it

Private Outside As LongLong                ' the connections that other programs (and other threads of this one) have to objects of this one, and to its class factories
Private Served As Long                     ' 1 once there was one
Public PerThread HeldHere As LongLong      ' those to objects of this thread
Private Table(0 To 4) As LongLong
Private FactoryHolds(0 To 4) As LongLong
Private FirstThread As Long                ' the one that waits in OfferRun
Private Declare Function PostThreadMessageW Lib "user32" (ByVal idThread As Long, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long

' Before Main: how the program was started. Registering is all that it does then. Threads: ProjectFile.ServerThreads.
Public Sub OfferStart(ByVal Threads As Long)
    Dim w As Variant, done As Long, one As Long
    FirstThread = SysThreadId()
    OleStart
    ProxiesReady True
    ServeAsk = AddressOf OfferQuery
    ServeLoop = AddressOf OfferRun
    ServeHolds = AddressOf OfferHolds
    For Each w In Split(LCase$(SysCommandLine()), " ")
        If Left$(w, 1) = "/" Or Left$(w, 1) = "-" Then
            Select Case Mid$(w, 2)
            Case "embedding", "automation": StartedMode = 1
            Case "regserver", "unregserver", "regserverperuser", "unregserverperuser"
                one = IIf(Right$(w, 4) = "user", 1, 0)
                done = ServeRegister(IIf(Mid$(w, 2, 2) = "un", 0, 1), one)
                If done = 0 Then SysExit 0 Else SysExit 5
            End Select
        End If
    Next
    If ProjectCarried Then FormsGone = AddressOf LookAgain
    If Threads <> 0 Then ApartsReady Threads
End Sub

Private Function LookAgain() As Long
    OfferWake
End Function

' After Main (Runtime.ProgramWait).
Public Function OfferRun(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim cookies() As Long, k As Long, since As LongLong, hr As Long
    ReDim cookies(0 To ServeCount())
    OfferAll cookies
    since = SysMilliseconds()
    Do
        If FormLoop <> 0 Then ObjDefault FormLoop, 0, 0
        If AtomicAdd(Outside, 0) = 0 Then
            If StartedMode = 0 Or Served <> 0 Or SysMilliseconds() - since > FIRST_WAIT Then
                ' (nobody can ask any more: what came before that is still answered)
                hr = CoSuspendClassObjects()
                SysDoEvents
                If Unused() Then
                    ' (then the classes go, and what was on its way to them meanwhile is answered too: after that nothing can come any more)
                    For k = 0 To ServeCount() - 1
                        If cookies(k) <> 0 Then hr = CoRevokeClassObject(cookies(k))
                    Next
                    SysDoEvents
                    If Unused() Then Exit Do
                    OfferAll cookies
                Else
                    hr = CoResumeClassObjects()
                End If
            End If
        End If
        hr = MsgWaitForMultipleObjects(0, 0, 0, IIf(Served = 0, 1000, -1), &H4FF)     ' QS_ALLINPUT
        SysDoEvents
        If ProjectCarried Then CarryServe
    Loop
    If ServeApart <> 0 Then ApartsEnd
End Function

' Windows can give others the class factories from now on.
Private Sub OfferAll(Cookies() As Long)
    Dim k As Long, hr As Long
    For k = 0 To ServeCount() - 1
        Cookies(k) = Offered(k)
    Next
    hr = CoResumeClassObjects()
End Sub

' Nobody has anything of this program, and no form is loaded.
Private Function Unused() As Boolean
    Unused = (AtomicAdd(Outside, 0) = 0)
    If Unused And FormLoop <> 0 Then Unused = (ComCall(FormLoop, -1, -1, 0) = 0)
End Function

' Something changed on another thread that may end the program: the first one shall look.
Public Sub OfferWake()
    Dim rc As Long
    If SysThreadId() <> FirstThread Then rc = PostThreadMessageW(FirstThread, 0, 0, 0)
End Sub

' Class number K can be had from now on. What ends that, 0: others cannot make objects of it.
Private Function Offered(ByVal K As Long) As Long
    Dim g As Guid, f As LongLong, once As Boolean, id As LongLong, hr As Long
    id = ServeClassAt(K, once)
    If id = 0 Then Exit Function
    g.Hi = IID_TAIL
    If ServeClass(id, VarPtr(g), VarPtr(f)) < 0 Then Exit Function
    ' CLSCTX_LOCAL_SERVER; REGCLS_SUSPENDED with REGCLS_SINGLEUSE (each object has a process of its own) or REGCLS_MULTIPLEUSE
    hr = CoRegisterClassObject(id, f, 4, 4 + IIf(once, 0, 1), VarPtr(Offered))
    ObjRelease f
End Function

' ---------------------------------------------------------------- who holds an object
' COM asks an object for IExternalConnection when it is about to give it to another process, and tells of each connection there.

Public Function OfferQuery(ByVal At As LongLong, ByVal Info As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    If MemLongLong(Iid) = 25 And MemLongLong(Iid + 8) = IID_TAIL Then
        Table(0) = AddressOf SideQuery: Table(1) = AddressOf EnumAddRef: Table(2) = AddressOf EnumRelease
        Table(3) = AddressOf OutsideMore: Table(4) = AddressOf OutsideLess
        ' (COM asks on the thread of the object)
        MemLongLong(Out) = SideNew(VarPtr(Table(0)), At, VarPtr(HeldHere))
    Else
        OfferQuery = AskMore(At, Info, Iid, Out)
    End If
End Function

' The same for the class factory at This. A client has that before it has its first object: without this the program could end in between.
Public Function OfferHolds(ByVal This As LongLong, ByVal Out As LongLong) As Long
    FactoryHolds(0) = AddressOf HoldsQuery: FactoryHolds(1) = AddressOf EnumAddRef: FactoryHolds(2) = AddressOf EnumRelease
    FactoryHolds(3) = AddressOf OutsideMore: FactoryHolds(4) = AddressOf OutsideLess
    MemLongLong(Out) = SideNew(VarPtr(FactoryHolds(0)), This, VarPtr(HeldHere))
End Function

Public Function HoldsQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    HoldsQuery = FactoryQuery(MemLongLong(This + 16), Iid, Out)
End Function

Public Function OutsideMore(ByVal This As LongLong, ByVal Kind As Long, ByVal Reserved As Long) As Long
    If (Kind And 1) = 0 Then Exit Function                                ' EXTCONN_STRONG
    Served = 1
    AtomicAdd MemLongLong(MemLongLong(This + 24)), 1
    OutsideMore = AtomicAdd(Outside, 1)
End Function

Public Function OutsideLess(ByVal This As LongLong, ByVal Kind As Long, ByVal Reserved As Long, ByVal LastCloses As Long) As Long
    If (Kind And 1) = 0 Then Exit Function
    AtomicAdd MemLongLong(MemLongLong(This + 24)), -1
    OutsideLess = AtomicAdd(Outside, -1)
    If OutsideLess = 0 Then OfferWake
End Function
