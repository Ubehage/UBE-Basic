Attribute VB_Name = "SysProxy"
' Calls between a program and an ActiveX EXE that is not registered (compiler/DESIGN.md "ActiveX EXE"). Windows carries IDispatch from one
' process to the other by itself. For the other interfaces of a type library it looks into the registry; here it is told of them for this
' process only: the program holds the descriptions as TYPELIB resources (1: of what it offers itself, from 2 on of the ActiveX EXEs it uses).
' The EXE may be a later one than the program was compiled for, with other GUIDs beside the ones that the program knows: both sides must
' go by the same description, so that of the EXE itself counts more (ProxiesFrom).
Option Explicit

Private Declare Function CoRegisterClassObject Lib "ole32" (ByVal rclsid As LongPtr, ByVal pUnk As LongPtr, ByVal dwClsContext As Long, _
    ByVal flags As Long, ByVal lpdwRegister As LongPtr) As Long
Private Declare Function CoRegisterPSClsid Lib "ole32" (ByVal riid As LongPtr, ByVal rclsid As LongPtr) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal regkind As Long, ByVal pptlib As LongPtr) As Long
Private Declare Function CreateProxyFromTypeInfo Lib "rpcrt4" (ByVal pTypeInfo As LongPtr, ByVal punkOuter As LongPtr, ByVal riid As LongPtr, _
    ByVal ppProxy As LongPtr, ByVal ppv As LongPtr) As Long
Private Declare Function CreateStubFromTypeInfo Lib "rpcrt4" (ByVal pTypeInfo As LongPtr, ByVal riid As LongPtr, ByVal punkServer As LongPtr, _
    ByVal ppStub As LongPtr) As Long
Private Declare Function LoadRegTypeLib Lib "oleaut32" (ByVal rguid As LongPtr, ByVal wVerMajor As Integer, ByVal wVerMinor As Integer, ByVal lcid As Long, ByVal pptlib As LongPtr) As Long
Private Declare Function FindResourceW Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpName As LongPtr, ByVal lpType As LongPtr) As LongPtr

Private Declare Function QueryPathOfRegTypeLib Lib "oleaut32" (ByVal rguid As LongPtr, ByVal wVerMajor As Integer, ByVal wVerMinor As Integer, ByVal lcid As Long, ByVal lpbstrPathName As LongPtr) As Long

' An EXE with arrays of its classes has a second description under this number, for the marshaller alone: with arrays of IDispatch. By
' "array of a class" Windows' marshaller clears only half of the place for the array's address, and the server fails now and then.
Private Const WIRE_LIB As Long = 1000
Private Const E_NOINTERFACE As Long = &H80004002
Private Const IID_TAIL As LongLong = &H46000000000000C0^
Private Const ALIAS_AT As Long = 64        ' TYPEATTR.tdescAlias: what an alias means (a pointer or a reference, and at + 8 its kind)

Private Table(0 To 4) As LongLong          ' of the one object that makes proxies and stubs
Private This1(0 To 0) As LongLong          ' that object
Private Known() As LongLong                ' per interface its GUID (two halves) and its ITypeInfo
Private KnownCount As Long
Private KnownLock As LongLong
Private ReadyLock As LongLong              ' while a library is learnt: another thread that needs it waits until all of it is known
Private Told As Long                       ' 1: the first library is known, 2: the others are, 3: all (set when that is done, not before)
Private MakerId(0 To 1) As LongLong        ' the class of that object: one of this process alone, any GUID will do that nobody else has
Private Files As String                    ' the EXEs whose descriptions are known, "|path|"

' The interfaces of the program's own library (Own) or of those it uses can go to another process and come from it.
Public Sub ProxiesReady(ByVal Own As Boolean)
    Dim k As Long, lib As LongLong, cookie As Long, hr As Long, path As String
    If (AtomicAdd(Told, 0) And IIf(Own, 1, 2)) <> 0 Then Exit Sub
    If FindResourceW(SysInstance(), IIf(Own, 1, 2), StrPtr("TYPELIB")) = 0 Then Exit Sub
    LearnBegins
    If (Told And IIf(Own, 1, 2)) <> 0 Then SysLockLeaveAt VarPtr(ReadyLock): Exit Sub
    If Told = 0 Then
        Table(0) = AddressOf MakerQuery: Table(1) = AddressOf MakerCount: Table(2) = AddressOf MakerCount
        Table(3) = AddressOf MakerProxy: Table(4) = AddressOf MakerStub
        This1(0) = VarPtr(Table(0))
    End If
    MakerId(0) = VarPtr(Table(0)): MakerId(1) = &H5542455F50524F58^
    hr = CoRegisterClassObject(VarPtr(MakerId(0)), VarPtr(This1(0)), 1, 1, VarPtr(cookie))       ' CLSCTX_INPROC_SERVER, REGCLS_MULTIPLEUSE
    path = SysExePath()
    k = IIf(Own, 1, 2)
    If Own And FindResourceW(SysInstance(), WIRE_LIB, StrPtr("TYPELIB")) <> 0 Then k = WIRE_LIB
    Do While FindResourceW(SysInstance(), k, StrPtr("TYPELIB")) <> 0
        If LoadTypeLibEx(StrPtr(path & "\" & k), 2, VarPtr(lib)) >= 0 Then
            Learn lib, VarPtr(MakerId(0))
            If Not Own Then LearnRegistered lib
            ObjRelease lib
        End If
        If Own Then Exit Do
        k = k + 1
    Loop
    AtomicAdd Told, IIf(Own, 1, 2)
    SysLockLeaveAt VarPtr(ReadyLock)
End Sub

Private Sub LearnBegins()
    SysLockEnterAt VarPtr(ReadyLock)
#If LockCheck Then
    LockOuter
#End If
End Sub

Public Function ProxiesKnown() As Boolean
    ProxiesKnown = (Told <> 0)
End Function

' The same maker for another apartment, which COM asks for one of its own.
Public Sub ProxiesHere()
    Dim cookie As Long, hr As Long
    If Told <> 0 Then hr = CoRegisterClassObject(VarPtr(MakerId(0)), VarPtr(This1(0)), 1, 1, VarPtr(cookie))
End Sub

' The program is about to use the ActiveX EXE Path, which its folder holds.
Public Sub ProxiesFrom(ByVal Path As String)
    Dim lib As LongLong, known_ As Boolean
    LearnBegins
    known_ = InStr(Files, "|" & LCase$(Path) & "|") > 0
    If Not known_ Then Files = Files & "|" & LCase$(Path) & "|"
    If Not known_ And MakerId(1) <> 0 Then
        If LoadTypeLibEx(StrPtr(Path & "\" & WIRE_LIB), 2, VarPtr(lib)) < 0 Then If LoadTypeLibEx(StrPtr(Path), 2, VarPtr(lib)) < 0 Then lib = 0
        If lib <> 0 Then
            Learn lib, VarPtr(MakerId(0))
            LearnRegistered lib                                           ' (Windows starts a registered one rather than this)
            ObjRelease lib
        End If
    End If
    SysLockLeaveAt VarPtr(ReadyLock)
End Sub

' The library that the registry names for the GUID of Lib1, of the same major version: the newest there is.
Private Sub LearnRegistered(ByVal Lib1 As LongLong)
    Dim attr As LongLong, other As LongLong, hr As Long, done As Long, path As LongLong
    If ComCall(Lib1, 7, VarPtr(attr)) < 0 Then Exit Sub                   ' ITypeLib.GetLibAttr
    hr = -1
    If QueryPathOfRegTypeLib(attr, MemInteger(attr + 24), MemInteger(attr + 26), 0, VarPtr(path)) >= 0 And path <> 0 Then
        hr = LoadTypeLibEx(StrPtr(ComText(path) & "\" & WIRE_LIB), 2, VarPtr(other))
        SysFreeString path
    End If
    If hr < 0 Then other = 0: hr = LoadRegTypeLib(attr, MemInteger(attr + 24), MemInteger(attr + 26), 0, VarPtr(other))
    done = ComCall(Lib1, 12, attr)                                          ' ReleaseTLibAttr
    If hr < 0 Or other = 0 Then Exit Sub
    Learn other, VarPtr(MakerId(0))
    ObjRelease other
End Sub

Private Sub Learn(ByVal Lib1 As LongLong, ByVal Clsid As LongLong)
    Dim i As Long, info As LongLong, attr As LongLong, kind As Long, flags As Long, other As LongLong, ref As Long, id As Guid, plain As Guid, hr As Long
    plain.Lo = &H20420^: plain.Hi = IID_TAIL                              ' what carries IDispatch
    For i = 0 To ComCall(Lib1, 3) - 1                                     ' ITypeLib.GetTypeInfoCount
        If ComCall(Lib1, 4, i, VarPtr(info)) >= 0 Then
            If ComCall(info, 3, VarPtr(attr)) >= 0 Then                   ' ITypeInfo.GetTypeAttr
                id.Lo = MemLongLong(attr): id.Hi = MemLongLong(attr + 8)
                kind = MemLong(attr + 44): flags = MemInteger(attr + 58)
                ref = -1
                If kind = 6 Then If MemInteger(attr + ALIAS_AT + 8) = 29 Then ref = MemLong(attr + ALIAS_AT)
                hr = ComCall(info, 19, attr)                             ' ReleaseTypeAttr
                If ref <> -1 Then
                    ' (a GUID that an interface had before it got more members: OldLibrary.cls)
                    other = 0
                    If ComCall(info, 14, ref, VarPtr(other)) >= 0 Then
                        ObjRelease info: info = other
                        If ComCall(info, 3, VarPtr(attr)) >= 0 Then kind = MemLong(attr + 44): flags = MemInteger(attr + 58): hr = ComCall(info, 19, attr)
                    End If
                End If
                If kind = 4 And (flags And &H40) = 0 Then
                    hr = CoRegisterPSClsid(VarPtr(id), VarPtr(plain))
                ElseIf kind = 4 Or (kind = 3 And (flags And &H140) <> 0) Then
                    other = 0
                    If kind = 4 Then
                        ' the table side of a dual interface
                        If ComCall(info, 8, -1, VarPtr(ref)) >= 0 Then hr = ComCall(info, 14, ref, VarPtr(other))
                    Else
                        other = info: ObjAddRef other
                    End If
                    If other <> 0 Then
                        ' (the description is kept as long as the program runs)
                        SysLockEnterAt VarPtr(KnownLock)
                        ReDim Preserve Known(0 To KnownCount * 3 + 2)
                        Known(KnownCount * 3) = id.Lo: Known(KnownCount * 3 + 1) = id.Hi: Known(KnownCount * 3 + 2) = other
                        KnownCount = KnownCount + 1
                        SysLockLeaveAt VarPtr(KnownLock)
                        hr = CoRegisterPSClsid(VarPtr(id), Clsid)
                    End If
                End If
            End If
            ObjRelease info
        End If
    Next
End Sub

' (What was learned last counts.)
Private Function InfoOf(ByVal Iid As LongLong) As LongLong
    Dim k As Long
    SysLockEnterAt VarPtr(KnownLock)
    For k = KnownCount - 1 To 0 Step -1
        If Known(3 * k) = MemLongLong(Iid) And Known(3 * k + 1) = MemLongLong(Iid + 8) Then InfoOf = Known(3 * k + 2): Exit For
    Next
    SysLockLeaveAt VarPtr(KnownLock)
End Function

' ---------------------------------------------------------------- IPSFactoryBuffer

Public Function MakerQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8)
    MemLongLong(Out) = 0
    MakerQuery = E_NOINTERFACE
    If Not (lo = 0 And hi = IID_TAIL) And Not (lo = &H101A593BD5F569D0^ And hi = &H7ABF2D2B000869B5^) Then Exit Function
    MemLongLong(Out) = This
    MakerQuery = 0
End Function

Public Function MakerCount(ByVal This As LongLong) As Long
    MakerCount = 2
End Function

Public Function MakerProxy(ByVal This As LongLong, ByVal Outer As LongLong, ByVal Iid As LongLong, ByVal Proxy As LongLong, ByVal Out As LongLong) As Long
    Dim info As LongLong
    info = InfoOf(Iid)
    If info = 0 Then MakerProxy = E_NOINTERFACE Else MakerProxy = CreateProxyFromTypeInfo(info, Outer, Iid, Proxy, Out)
End Function

Public Function MakerStub(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Server As LongLong, ByVal Out As LongLong) As Long
    Dim info As LongLong
    info = InfoOf(Iid)
    If info = 0 Then MakerStub = E_NOINTERFACE Else MakerStub = CreateStubFromTypeInfo(info, Iid, Server, Out)
End Function
