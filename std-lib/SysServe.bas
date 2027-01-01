Attribute VB_Name = "SysServe"
' A component (compiler/DESIGN.md "Components"): what the system and the programs that load the library ask of it. The module that the
' compiler writes for the component (ComServer.WriteServer) has the DLL's functions, which call these, and three that these call:
' Maker(i, out) makes an object of class number i (-1: runs Sub Main), Starter(i, source, sink, out) connects another program's sink to the
' events of an object, Halter(i, sender, alive) ends that,
' Stand(i, o, out) makes a stand-in of class number i for the object o of others (-1: gives the object that the stand-in o is for, not counted).
Option Explicit

Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_NOTIMPL As Long = &H80004001
Private Const E_POINTER As Long = &H80004003
Private Const CLASS_E_NOAGGREGATION As Long = &H80040110
Private Const CLASS_E_CLASSNOTAVAILABLE As Long = &H80040111
Private Const CONNECT_E_NOCONNECTION As Long = &H80040200
Private Const CONNECT_E_CANNOTCONNECT As Long = &H80040202
Private Const IID_TAIL As LongLong = &H46000000000000C0^
Private Const CP_TAIL As LongLong = &H071D3400AA009CB6^      ' the second half of the GUIDs of IConnectionPoint and its kin
Private Const IID_CONTAINER As LongLong = &H101ABAB4B196B284^
Private Const IID_POINT As LongLong = &H101ABAB4B196B286^
Private Const IID_POINTS As LongLong = &H101ABAB4B196B285^
Private Const CI_TAIL As LongLong = &H51B84B00AA00E39D^

Private Const NOTIFY_LO As LongLong = &H101AEFF19BFBBC02^     ' IPropertyNotifySink
Private Const NOTIFY_HI As LongLong = &H071D3400AA00ED84^

Public ServeControl As LongLong            ' Carriers.CarryAsk, from the first ActiveX control on
Public ServeKept As LongLong               ' Kept.KeptAsk, in a component with a class that has Persistable = 1
Public ServePages As LongLong              ' Ports.AskPages, in a component with property pages
Public ServeKeys As LongLong               ' Licensing.KeyAsk, in a component whose controls need a license key
Public ServeHolds As LongLong              ' SysOffer.OfferHolds, in an ActiveX EXE: others hold a class factory of it
Private ClassMisc() As String              ' per class: of a control the OLEMISC_ flags as a number, else "",
Private ClassImage() As String             ' and the number of its bitmap for a toolbox or ""
Private ClassEvents() As String            ' on Linux the names of its events (ComServer.EventNames)
Private Maker As LongLong
Private Starter As LongLong
Private Halter As LongLong
Private LibName As String
Private LibId(0 To 1) As LongLong
Private LibText As String
Private ClassName() As String              ' per class: its name,
Private ClassText() As String              ' its GUID as text,
Private ClassId() As LongLong              ' and as two halves (2 * i, 2 * i + 1),
Private ClassMade() As Boolean             ' whether others may make objects of it,
Private ClassOnce() As Boolean             ' whether each object gets a process of its own (an ActiveX EXE; Instancing SingleUse),
Private SourceId() As LongLong             ' and the GUID of the interface of its events, 0: it has none
Private ClassCount As Long
Private Former() As LongLong               ' GUIDs that an interface had before it got more members: per one that (two halves), the one it has now
Private FormerCount As Long                ' (two halves), and the number of its class when it is that of events, else -1
Private Held As LongLong                   ' class factories alive, and their locks
Private MainState As LongLong              ' of Sub Main: 0 not run, 1 running, 2 done
Private MainThread As Long
Private PerThread MainHere As Long         ' the same for this thread, in a program where each runs Sub Main (ServeApart)

' Table: "library|GUID|class|GUID|1 when it can be made, 2 SingleUse|GUID of the events|OLEMISC_ of a control|number of its bitmap;class|...".
Public Sub ServeReady(ByVal Make As LongPtr, ByVal Start As LongPtr, ByVal Halt As LongPtr, ByVal Stand As LongPtr, ByVal Table As String)
    Dim rows() As String, f() As String, k As Long, at As Long
    Maker = Make: Starter = Start: Halter = Halt
    at = InStr(Table, "|")
    LibName = Left$(Table, at - 1)
    LibText = "{" & Mid$(Table, at + 1, 36) & "}"
    ReadGuid Mid$(Table, at + 1, 36), VarPtr(LibId(0))
    rows = Split(Mid$(Table, at + 38), ";")
    ClassCount = UBound(rows) + 1
    ReDim ClassName(0 To ClassCount): ReDim ClassText(0 To ClassCount): ReDim ClassMade(0 To ClassCount): ReDim ClassOnce(0 To ClassCount)
    ReDim ClassMisc(0 To ClassCount): ReDim ClassImage(0 To ClassCount): ReDim ClassEvents(0 To ClassCount)
    ReDim ClassId(0 To 2 * ClassCount + 1): ReDim SourceId(0 To 2 * ClassCount + 1)
    For k = 0 To ClassCount - 1
        f = Split(rows(k), "|")
        ClassName(k) = f(0)
        ClassText(k) = f(1)
        ReadGuid f(1), VarPtr(ClassId(2 * k))
        ClassMisc(k) = f(4): ClassImage(k) = f(5): ClassEvents(k) = f(6)
        ClassMade(k) = (f(2) <> "0"): ClassOnce(k) = (f(2) = "2")
        If f(3) <> "" Then ReadGuid f(3), VarPtr(SourceId(2 * k))
        If UBound(f) > 6 Then KeepFormer f(8), f(7), -1: KeepFormer f(9), f(3), k
    Next
    ServeAsk = AddressOf AskMore
    ServeStand = Stand
    ServeGone = AddressOf SourceGone
    If ProjectHomes Then
        If ServeInstance <> 0 Then HereReady Make
    End If
    OleReady
End Sub

Private Sub KeepFormer(ByVal List As String, ByVal Current As String, ByVal K As Long)
    Dim w() As String, i As Long
    w = Split(List, ",")
    For i = 0 To UBound(w)
        ReDim Preserve Former(0 To 5 * FormerCount + 4)
        ReadGuid w(i), VarPtr(Former(5 * FormerCount))
        ReadGuid Current, VarPtr(Former(5 * FormerCount + 2))
        Former(5 * FormerCount + 4) = K
        FormerCount = FormerCount + 1
    Next
End Sub

' Where the GUID is that the interface Iid has now, 0: it is none of those from before. K: the class whose events it has, -1: an interface.
Private Function NowOf(ByVal Iid As LongLong, ByVal K As Long) As LongLong
    Dim i As Long
    For i = 0 To FormerCount - 1
        If Former(5 * i) = MemLongLong(Iid) And Former(5 * i + 1) = MemLongLong(Iid + 8) And Former(5 * i + 4) = K Then NowOf = VarPtr(Former(5 * i + 2)): Exit Function
    Next
End Function

' The GUID Text (without braces) to the 16 bytes at At: its first three numbers are stored with the lowest byte first.
Public Sub ReadGuid(ByVal Text As String, ByVal At As LongLong)
    Dim k As Long
    Text = Replace(Text, "-", "")
    For k = 0 To 15
        MemByte(At + (Asc(Mid$("DCBAFEHGIJKLMNOP", k + 1, 1)) - 65)) = Val("&H" & Mid$(Text, 2 * k + 1, 2))
    Next
End Sub

' ---------------------------------------------------------------- the library's functions

Public Function ServeClass(ByVal Clsid As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim k As Long
    If Out = 0 Then ServeClass = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    ServeClass = CLASS_E_CLASSNOTAVAILABLE
    For k = 0 To ClassCount - 1
        If ClassMade(k) Then
            If ClassId(2 * k) = MemLongLong(Clsid) And ClassId(2 * k + 1) = MemLongLong(Clsid + 8) Then
                ServeClass = FactoryFor(k, Iid, Out, IIf(ServeApart <> 0, 1, 0) + IIf(ServeHolds <> 0, 2, 0))
                Exit Function
            End If
        End If
    Next
    If ServePages = 0 Then Exit Function
    k = ComCall(ServePages, -1, -1, Clsid, 0)
    If k >= 0 Then ServeClass = FactoryFor(ClassCount + k, Iid, Out, 0)
End Function

Private Function FactoryFor(ByVal K As Long, ByVal Iid As LongLong, ByVal Out As LongLong, ByVal Routes As LongLong) As Long
    Dim f As LongLong
    FactoryTable(0) = AddressOf FactoryQuery: FactoryTable(1) = AddressOf EnumAddRef: FactoryTable(2) = AddressOf FactoryRelease
    FactoryTable(3) = AddressOf FactoryCreate: FactoryTable(4) = AddressOf FactoryLock
    FactoryTable(5) = AddressOf FactoryInfo: FactoryTable(6) = AddressOf FactoryKey: FactoryTable(7) = AddressOf FactoryCreateLic
    f = MemAlloc(32)
    MemLongLong(f) = VarPtr(FactoryTable(0))
    MemLongLong(f + 8) = 1
    MemLongLong(f + 16) = K
    MemLongLong(f + 24) = Routes
    AtomicAdd Held, 1
    FactoryFor = FactoryQuery(f, Iid, Out)
    FactoryRelease f
End Function

' A class factory for class number K whose objects are made on the thread that calls it.
Public Function ServeFactory(ByVal K As Long) As LongLong
    Dim g As Guid
    g.Hi = IID_TAIL
    If ClassMade(K) Then K = FactoryFor(K, VarPtr(g), VarPtr(ServeFactory), 0)
End Function

' The number of the class that is called Name ("library.class"), -1: others cannot make objects of it.
Public Function ServeNumber(ByVal Name As String) As Long
    For ServeNumber = 0 To ClassCount - 1
        If ClassMade(ServeNumber) Then If LCase$(Name) = LCase$(LibName & "." & ClassName(ServeNumber)) Then Exit Function
    Next
    ServeNumber = -1
End Function

' Main has run on this thread, or has begun to.
Public Sub ServeMainRan()
    MainHere = 2
End Sub

' The library stays in memory for one more thing (1), or one less (-1).
Public Sub ServeHold(ByVal More As Long)
    AtomicAdd Held, More
End Sub

' How many classes there are, and where the CLSID of class number K is, 0: others cannot make objects of it.
Public Function ServeCount() As Long
    ServeCount = ClassCount
End Function

Public Function ServeClassAt(ByVal K As Long, ByRef Once As Boolean) As LongLong
    Once = ClassOnce(K)
    If ClassMade(K) Then ServeClassAt = VarPtr(ClassId(2 * K))
End Function

' 0: nobody uses the DLL any more, it can be unloaded.
Public Function ServeIdle() As Long
    ServeIdle = 1
    If AtomicAdd(MemLongLong(ServeObjects), 0) <> 0 Or AtomicAdd(Held, 0) <> 0 Or StrayObjects <> 0 Then Exit Function
    If GuiAtEnd <> 0 Then If ComCall(GuiAtEnd, -1, 0, 0) <> 0 Then Exit Function
    If ThreadsRunning() Then Exit Function
    If ProjectHomes Then
        ' (another thread has variables, and what tells its end)
        If Not HereAlone() Then Exit Function
    End If
    OleForget
    ServeIdle = 0
End Function

' The system takes the library out of memory (Ending 0), or the whole process ends.
Public Sub ServeLeave(ByVal Ending As LongLong)
    If ProjectHomes Then
        If Ending = 0 Then ServeThread = 0 Else If HereEndsLate() Then HereEnd
    End If
    If FilesAtEnd <> 0 Then ObjDefault FilesAtEnd, 0, 0
    OleLeave Ending
End Sub

' "library.class" at Name: its GUID to Out. 0: done, 1: there is no such class to make.
Public Function ServeName(ByVal Name As LongLong, ByVal Out As LongLong) As Long
    Dim k As Long, s As String
    ServeName = 1
    s = LCase$(ComWide(Name))
    For k = 0 To ClassCount - 1
        If ClassMade(k) And s = LCase$(LibName & "." & ClassName(k)) Then
            MemLongLong(Out) = ClassId(2 * k)
            MemLongLong(Out + 8) = ClassId(2 * k + 1)
            ServeName = 0
            Exit Function
        End If
    Next
End Function

' regsvr32 /n /i:user: the same for the user alone, which needs no administrator.
Public Function ServeInstall(ByVal Wanted As LongLong, ByVal How As LongLong) As Long
    If How <> 0 Then If LCase$(ComWide(How)) = "user" Then ServeInstall = ServeRegister(Wanted And 1, 1)
End Function

' regsvr32: the classes and their library into the registry (Wanted 1) or out of it. OneUser 1: only for the user.
Public Function ServeRegister(ByVal Wanted As Long, ByVal OneUser As Long) As Long
    Dim k As Long
    For k = 0 To ClassCount - 1
        If ClassMade(k) Then
            ServeRegister = OleRegisterClass(LibName & "." & ClassName(k), "{" & ClassText(k) & "}", LibText, Wanted, OneUser)
            If ServeRegister <> 0 Then Exit Function
            If ClassMisc(k) <> "" And Wanted <> 0 Then ServeRegister = OleRegisterControl("{" & ClassText(k) & "}", ClassMisc(k), ClassImage(k), OneUser)
            If ServeRegister <> 0 Then Exit Function
            If ClassMisc(k) <> "" And Wanted <> 0 And ServePages <> 0 Then OleRegisterVerb "{" & ClassText(k) & "}", OneUser
        End If
    Next
    If ServePages <> 0 Then ServeRegister = ComCall(ServePages, -1, -2, Wanted, OneUser)
    If ServeRegister = 0 Then ServeRegister = OleRegisterLibrary(VarPtr(LibId(0)), Wanted, OneUser)
End Function

' ---------------------------------------------------------------- class factories
' +0 the table, +8 its count, +16 the number of the class; behind those the numbers of the property pages, +24 1: ServeApart makes the objects,
' + 2: it is one that Windows gives to other programs, and who has it keeps the program running (ServeHolds).

Private FactoryTable(0 To 7) As LongLong

' It is that of a control, and those need the license key.
Private Function NeedsKey(ByVal This As LongLong) As Boolean
    If ServeKeys = 0 Or MemLongLong(This + 16) >= ClassCount Then Exit Function
    NeedsKey = (ClassMisc(MemLongLong(This + 16)) <> "")
End Function

Public Function FactoryQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    FactoryQuery = E_NOINTERFACE
    If MemLongLong(Iid + 8) = CP_TAIL And MemLongLong(Iid) = &H101ABAB4B196B28F^ Then     ' IClassFactory2
        If Not NeedsKey(This) Then Exit Function
    ElseIf MemLongLong(Iid + 8) <> IID_TAIL Then
        Exit Function
    ElseIf MemLongLong(Iid) = 25 And MemLongLong(This + 24) >= 2 Then
        FactoryQuery = ComCall(ServeHolds, -1, This, Out)                                      ' IExternalConnection
        Exit Function
    ElseIf MemLongLong(Iid) <> 0 And MemLongLong(Iid) <> 1 Then
        Exit Function
    End If
    MemLongLong(Out) = This
    FactoryQuery = EnumAddRef(This) And 0
End Function

Public Function FactoryRelease(ByVal This As LongLong) As Long
    FactoryRelease = AtomicAdd(MemLongLong(This + 8), -1)
    If FactoryRelease > 0 Then Exit Function
    MemFree This
    AtomicAdd Held, -1
End Function

' LICINFO: its size, whether RequestLicKey gives the key here, and whether CreateInstance works here.
Public Function FactoryInfo(ByVal This As LongLong, ByVal Out As LongLong) As Long
    If Out = 0 Then FactoryInfo = E_POINTER: Exit Function
    MemLong(Out + 4) = -CLng(ComCall(ServeKeys, -1, 0, 0, 0) = 0)
    MemLong(Out + 8) = MemLong(Out + 4)
End Function

Public Function FactoryKey(ByVal This As LongLong, ByVal Reserved As Long, ByVal Out As LongLong) As Long
    If Out = 0 Then FactoryKey = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    FactoryKey = ComCall(ServeKeys, -1, 2, 0, Out)
End Function

Public Function FactoryCreateLic(ByVal This As LongLong, ByVal Outer As LongLong, ByVal Reserved As LongLong, ByVal Iid As LongLong, ByVal Key As LongLong, _
    ByVal Out As LongLong) As Long
    If Out = 0 Then FactoryCreateLic = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    FactoryCreateLic = ComCall(ServeKeys, -1, 1, Key, 0)
    If FactoryCreateLic = 0 Then FactoryCreateLic = MakeOne(This, Outer, Iid, Out)
End Function

Public Function FactoryCreate(ByVal This As LongLong, ByVal Outer As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    If Out = 0 Then FactoryCreate = E_POINTER: Exit Function
    MemLongLong(Out) = 0
    If NeedsKey(This) Then FactoryCreate = ComCall(ServeKeys, -1, 0, 0, 0): If FactoryCreate <> 0 Then Exit Function
    FactoryCreate = MakeOne(This, Outer, Iid, Out)
End Function

Private Function MakeOne(ByVal This As LongLong, ByVal Outer As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim p As LongLong
    If Outer <> 0 Then MakeOne = CLASS_E_NOAGGREGATION: Exit Function
    If (MemLongLong(This + 24) And 1) <> 0 Then MakeOne = ComCall(ServeApart, -1, MemLongLong(This + 16), Iid, Out): Exit Function
    MakeOne = RunMain()
    If MakeOne < 0 Then Exit Function
    If MemLongLong(This + 16) >= ClassCount Then MakeOne = ComCall(ServePages, -1, MemLongLong(This + 16) - ClassCount, Iid, Out): Exit Function
    MakeOne = ComCall(Maker, -1, MemLongLong(This + 16), VarPtr(p))
    If MakeOne < 0 Then Exit Function
    MakeOne = ComCall(p, 0, Iid, Out)
    ObjRelease p
End Function

Public Function FactoryLock(ByVal This As LongLong, ByVal Wanted As Long) As Long
    AtomicAdd Held, IIf(Wanted <> 0, 1, -1)
End Function

' Sub Main runs once, before the first object that others get. (It may itself ask for one.)
Private Function RunMain() As Long
    If ProjectHomes Then
        If ServeInstance <> 0 Then RunMain = HereBegin(Maker): Exit Function
    End If
    If ServeApart <> 0 Then
        If MainHere <> 0 Then Exit Function
        MainHere = 1
        RunMain = ComCall(Maker, -1, -1, 0)
        MainHere = IIf(RunMain < 0, 0, 2)
        Exit Function
    End If
    If AtomicAdd(MainState, 0) = 2 Then Exit Function
    Do Until AtomicCompareExchange(MainState, 1, 0) = 0
        If AtomicAdd(MainState, 0) = 2 Or MainThread = SysThreadId() Then Exit Function
        SysPause
    Loop
    MainThread = SysThreadId()
    RunMain = ComCall(Maker, -1, -1, 0)
    MainThread = 0
    AtomicExchange MainState, IIf(RunMain < 0, 0, 2)
End Function

' ---------------------------------------------------------------- more of what COM asks an object
' SysCom.ComQuery asks this for what it does not know. At: the object, Info: what others see of its class (ClassGen.WriteFace).

Public Function AskMore(ByVal At As LongLong, ByVal Info As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    AskMore = E_NOINTERFACE
    If Info = 0 Then Exit Function
    ' (an interface that has more members now begins with the older one)
    If FormerCount > 0 Then If NowOf(Iid, -1) <> 0 Then AskMore = ComQuery(At, NowOf(Iid, -1), Out): Exit Function
    If ServeControl <> 0 Then AskMore = ComCall(ServeControl, -1, At, Info, Iid, Out): If AskMore = 0 Then Exit Function Else AskMore = E_NOINTERFACE
    If ServeKept <> 0 Then AskMore = ComCall(ServeKept, -1, At, Info, Iid, Out): If AskMore = 0 Then Exit Function Else AskMore = E_NOINTERFACE
    If MemLongLong(Iid) = IID_CONTAINER And MemLongLong(Iid + 8) = CP_TAIL And (MemLongLong(Info + 120) <> 0 Or NotifyTaker(At) <> 0) Then
        MemLongLong(Out) = ConnectionsOf(At, Info)
        AskMore = 0
    ElseIf (MemLongLong(Iid) = &H101ABAB4B196B283^ And MemLongLong(Iid + 8) = CP_TAIL) Or _
        (MemLongLong(Iid) = &H11CEDBAAA6BC3AC0^ And MemLongLong(Iid + 8) = CI_TAIL) Then
        ' IProvideClassInfo, IProvideClassInfo2
        TellTable(0) = AddressOf SideQuery: TellTable(1) = AddressOf EnumAddRef: TellTable(2) = AddressOf EnumRelease
        TellTable(3) = AddressOf TellClass: TellTable(4) = AddressOf TellSource
        MemLongLong(Out) = SideNew(VarPtr(TellTable(0)), At, Info)
        AskMore = 0
    End If
End Function

' The IConnectionPointContainer of the object at At. Info 0: a component does not show its class.
Public Function ConnectionsOf(ByVal At As LongLong, ByVal Info As LongLong) As LongLong
    PlaceTable(0) = AddressOf SideQuery: PlaceTable(1) = AddressOf EnumAddRef: PlaceTable(2) = AddressOf EnumRelease
    PlaceTable(3) = AddressOf PlacesList: PlaceTable(4) = AddressOf PlaceFind
    ConnectionsOf = SideNew(VarPtr(PlaceTable(0)), At, Info)
End Function

' Who keeps the IPropertyNotifySinks of the object at At: Carriers.CarryAsk for a control, Givers.GiverAsk for a data consumer. 0: it has none.
Private Function NotifyTaker(ByVal At As LongLong) As LongLong
    If ServeControl <> 0 Then If ComCall(ServeControl, -1, At, -3, 0, 0) = 0 Then NotifyTaker = ServeControl: Exit Function
    If DataFace <> 0 Then If ComCall(DataFace, -1, At, -3, 0, 0) = 0 Then NotifyTaker = DataFace
End Function

' The number that others know the member Name of the object at At by, also of one of theirs, -1: it has none.
Public Function MemberNumber(ByVal At As LongLong, ByVal Name As String) As Long
    Dim p As LongLong, g As Guid, s As LongLong, k As Long
    MemberNumber = -1
    If Name = "" Then Exit Function
    g.Lo = &H20400^: g.Hi = IID_TAIL
    If ComCall(At, 0, VarPtr(g), VarPtr(p)) < 0 Then Exit Function
    g.Lo = 0: g.Hi = 0
    s = StrPtr(Name)
    If ComCall(p, 5, VarPtr(g), VarPtr(s), 1, SysTextLcid(), VarPtr(k)) >= 0 Then MemberNumber = k
    ObjRelease p
End Function

' Such an answer is a small object of its own. +0 its table, +8 its count, +16 the object, which it holds, +24 Info, +32 a place in a list.
Private PlaceTable(0 To 4) As LongLong
Private PointTable(0 To 7) As LongLong
Private ListTable(0 To 6) As LongLong
Private TellTable(0 To 4) As LongLong

Public Function SideNew(ByVal Table As LongLong, ByVal At As LongLong, ByVal Info As LongLong) As LongLong
    SideNew = MemAlloc(40)
    MemLongLong(SideNew) = Table
    MemLongLong(SideNew + 8) = 1
    MemLongLong(SideNew + 16) = At
    MemLongLong(SideNew + 24) = Info
    ObjAddRef At
End Function

Public Function SideQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    SideQuery = ComQuery(MemLongLong(This + 16), Iid, Out)
End Function

' One that is no part of the object, but has an identity of its own.
Public Function PointQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8)
    MemLongLong(Out) = 0
    PointQuery = E_NOINTERFACE
    If Not (lo = 0 And hi = IID_TAIL) Then
        If hi <> CP_TAIL Then Exit Function
        If lo <> IIf(MemLongLong(This) = VarPtr(PointTable(0)), IID_POINT, IID_POINTS) Then Exit Function
    End If
    MemLongLong(Out) = This
    PointQuery = EnumAddRef(This) And 0
End Function

Public Function TellClass(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    Dim k As Long
    k = MemLongLong(MemLongLong(This + 24) + 112) - 1
    TellClass = OleClassInfo(VarPtr(ClassId(2 * k)), IIf(ClassEvents(k) = "", "", ClassName(k) & "/" & ClassEvents(k)), Out)
End Function

Public Function TellSource(ByVal This As LongLong, ByVal Kind As Long, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0: MemLongLong(Out + 8) = 0
    If Kind <> 1 Then TellSource = &H80070057: Exit Function
    MemCopy Out, MemLongLong(This + 24) + 120, 16
End Function

' ---------------------------------------------------------------- events that go to other programs

Public Function PlaceFind(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim info As LongLong
    MemLongLong(Out) = 0
    info = MemLongLong(This + 24)
    PlaceFind = CONNECT_E_NOCONNECTION
    If MemLongLong(Iid) = NOTIFY_LO And MemLongLong(Iid + 8) = NOTIFY_HI And NotifyTaker(MemLongLong(This + 16)) <> 0 Then
        MemLongLong(Out) = PointNew(This)
        MemLongLong(MemLongLong(Out) + 32) = 1
        PlaceFind = 0
        Exit Function
    End If
    If info = 0 Then Exit Function
    If MemLongLong(info + 120) = 0 Then Exit Function
    If MemLongLong(Iid) <> MemLongLong(info + 120) Or MemLongLong(Iid + 8) <> MemLongLong(info + 128) Then If NowOf(Iid, MemLongLong(info + 112) - 1) = 0 Then Exit Function
    MemLongLong(Out) = PointNew(This)
    PlaceFind = 0
End Function

Private Function PointNew(ByVal This As LongLong) As LongLong
    PointTable(0) = AddressOf PointQuery: PointTable(1) = AddressOf EnumAddRef: PointTable(2) = AddressOf EnumRelease
    PointTable(3) = AddressOf PointFace: PointTable(4) = AddressOf PointPlaces: PointTable(5) = AddressOf PointAdvise
    PointTable(6) = AddressOf PointUnadvise: PointTable(7) = AddressOf PointList
    PointNew = SideNew(VarPtr(PointTable(0)), MemLongLong(This + 16), MemLongLong(This + 24))
End Function

Public Function PlacesList(ByVal This As LongLong, ByVal Out As LongLong) As Long
    ListTable(0) = AddressOf PointQuery: ListTable(1) = AddressOf EnumAddRef: ListTable(2) = AddressOf EnumRelease
    ListTable(3) = AddressOf ListNext: ListTable(4) = AddressOf ListSkip: ListTable(5) = AddressOf ListReset: ListTable(6) = AddressOf ListClone
    MemLongLong(Out) = SideNew(VarPtr(ListTable(0)), MemLongLong(This + 16), MemLongLong(This + 24))
End Function

' An object has one interface for events.
Public Function ListNext(ByVal This As LongLong, ByVal Count As Long, ByVal Out As LongLong, ByVal Got As LongLong) As Long
    Dim n As Long
    If Count > 0 And MemLongLong(This + 32) = 0 And MemLongLong(This + 24) <> 0 Then
        If MemLongLong(MemLongLong(This + 24) + 120) <> 0 Then
            MemLongLong(Out) = PointNew(This)
            MemLongLong(This + 32) = 1
            n = 1
        End If
    End If
    If Got <> 0 Then MemLong(Got) = n
    ListNext = IIf(n = Count, 0, 1)
End Function

Public Function ListSkip(ByVal This As LongLong, ByVal Count As Long) As Long
    ListSkip = IIf(Count > 1 - MemLongLong(This + 32), 1, 0)
    If Count > 0 Then MemLongLong(This + 32) = 1
End Function

Public Function ListReset(ByVal This As LongLong) As Long
    MemLongLong(This + 32) = 0
End Function

Public Function ListClone(ByVal This As LongLong, ByVal Out As LongLong) As Long
    ListClone = PlacesList(This, Out)
    MemLongLong(MemLongLong(Out) + 32) = MemLongLong(This + 32)
End Function

Public Function PointFace(ByVal This As LongLong, ByVal Out As LongLong) As Long
    If MemLongLong(This + 32) <> 0 Then MemLongLong(Out) = NOTIFY_LO: MemLongLong(Out + 8) = NOTIFY_HI: Exit Function
    MemCopy Out, MemLongLong(This + 24) + 120, 16
End Function

Public Function PointPlaces(ByVal This As LongLong, ByVal Out As LongLong) As Long
    Dim g As Guid
    g.Lo = IID_CONTAINER: g.Hi = CP_TAIL
    PointPlaces = ComQuery(MemLongLong(This + 16), VarPtr(g), Out)
End Function

Public Function PointList(ByVal This As LongLong, ByVal Out As LongLong) As Long
    MemLongLong(Out) = 0
    PointList = E_NOTIMPL
End Function

' The connections, by the address of the object with the events: +0 that, +8 its sender (ComServer's Class*), +16 the cookie, +24 the
' next one, +32 the number of the class.
Private Links(0 To 255) As LongLong
Private LinkLock As LongLong
Private LastCookie As Long

Public Function PointAdvise(ByVal This As LongLong, ByVal Sink As LongLong, ByVal Cookie As LongLong) As Long
    Dim p As LongLong, at As LongLong, n As LongLong, k As Long, s As LongLong, g As Guid
    MemLong(Cookie) = 0
    If Sink = 0 Then PointAdvise = E_POINTER: Exit Function
    at = MemLongLong(This + 16)
    If MemLongLong(This + 32) <> 0 Then
        g.Lo = NOTIFY_LO: g.Hi = NOTIFY_HI
        If ComCall(Sink, 0, VarPtr(g), VarPtr(p)) < 0 Then PointAdvise = CONNECT_E_CANNOTCONNECT: Exit Function
        PointAdvise = ComCall(NotifyTaker(at), -1, at, -1, p, Cookie)
        ObjRelease p
        Exit Function
    End If
    If ComCall(Sink, 0, MemLongLong(This + 24) + 120, VarPtr(p)) < 0 Then
        g.Lo = &H20400^: g.Hi = IID_TAIL
        If ComCall(Sink, 0, VarPtr(g), VarPtr(p)) < 0 Then PointAdvise = CONNECT_E_CANNOTCONNECT: Exit Function
    End If
    k = MemLongLong(MemLongLong(This + 24) + 112) - 1
    PointAdvise = ComCall(Starter, -1, k, at, p, VarPtr(s))
    ObjRelease p
    If PointAdvise < 0 Then Exit Function
    n = MemAlloc(40)
    MemLongLong(n) = at
    MemLongLong(n + 8) = s
    MemLongLong(n + 16) = AtomicAdd(LastCookie, 1)
    MemLongLong(n + 32) = k
    MemLong(Cookie) = MemLongLong(n + 16)
    p = VarPtr(Links((at \ 16) And 255))
    SysLockEnterAt VarPtr(LinkLock)
    MemLongLong(n + 24) = MemLongLong(p)
    MemLongLong(p) = n
    SysLockLeaveAt VarPtr(LinkLock)
End Function

Public Function PointUnadvise(ByVal This As LongLong, ByVal Cookie As Long) As Long
    If MemLongLong(This + 32) <> 0 Then PointUnadvise = ComCall(NotifyTaker(MemLongLong(This + 16)), -1, MemLongLong(This + 16), -2, CLngLng(Cookie), 0): Exit Function
    If Not Unlinked(MemLongLong(This + 16), Cookie, 1) Then PointUnadvise = CONNECT_E_NOCONNECTION
End Function

' Ends the connection Cookie (0: any one) of the object at At. False: it has none such.
Private Function Unlinked(ByVal At As LongLong, ByVal Cookie As Long, ByVal Alive As Long) As Boolean
    Dim p As LongLong, n As LongLong, hr As Long
    p = VarPtr(Links((At \ 16) And 255))
    SysLockEnterAt VarPtr(LinkLock)
    n = MemLongLong(p)
    Do While n <> 0
        If MemLongLong(n) = At And (Cookie = 0 Or MemLong(n + 16) = Cookie) Then
            MemLongLong(p) = MemLongLong(n + 24)
            Exit Do
        End If
        p = n + 24
        n = MemLongLong(p)
    Loop
    SysLockLeaveAt VarPtr(LinkLock)
    If n = 0 Then Exit Function
    hr = ComCall(Halter, -1, MemLongLong(n + 32), MemLongLong(n + 8), Alive)
    MemFree n
    Unlinked = True
End Function

' The object at At is gone (Runtime.EvFree).
Public Function SourceGone(ByVal At As LongLong) As Long
    Do While Unlinked(At, 0, 0): Loop
End Function
