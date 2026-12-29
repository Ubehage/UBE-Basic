Attribute VB_Name = "SysProxy"
' Calls between a program and an ActiveX EXE that is not registered (compiler/DESIGN.md "ActiveX EXE"). Windows carries IDispatch from one
' process to the other by itself. For the other interfaces of a type library it looks into the registry; here it is told of them for this
' process only: the program holds the descriptions as TYPELIB resources (1: of what it offers itself, from 2 on of the ActiveX EXEs it uses).
Option Explicit

Private Declare Function CoRegisterClassObject Lib "ole32" (ByVal rclsid As LongPtr, ByVal pUnk As LongPtr, ByVal dwClsContext As Long, _
    ByVal flags As Long, ByVal lpdwRegister As LongPtr) As Long
Private Declare Function CoRegisterPSClsid Lib "ole32" (ByVal riid As LongPtr, ByVal rclsid As LongPtr) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal regkind As Long, ByVal pptlib As LongPtr) As Long
Private Declare Function CreateProxyFromTypeInfo Lib "rpcrt4" (ByVal pTypeInfo As LongPtr, ByVal punkOuter As LongPtr, ByVal riid As LongPtr, _
    ByVal ppProxy As LongPtr, ByVal ppv As LongPtr) As Long
Private Declare Function CreateStubFromTypeInfo Lib "rpcrt4" (ByVal pTypeInfo As LongPtr, ByVal riid As LongPtr, ByVal punkServer As LongPtr, _
    ByVal ppStub As LongPtr) As Long
Private Declare Function FindResourceW Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpName As LongPtr, ByVal lpType As LongPtr) As LongPtr

Private Const E_NOINTERFACE As Long = &H80004002
Private Const IID_TAIL As LongLong = &H46000000000000C0^

Private Table(0 To 4) As LongLong          ' of the one object that makes proxies and stubs
Private This1(0 To 0) As LongLong          ' that object
Private Known() As LongLong                ' per interface its GUID (two halves) and its ITypeInfo
Private KnownCount As Long
Private Told As Long                       ' 1: the first library is known, 2: the others are, 3: all

' The interfaces of the program's own library (Own) or of those it uses can go to another process and come from it.
Public Sub ProxiesReady(ByVal Own As Boolean)
    Dim k As Long, lib As LongLong, id As Guid, cookie As Long, hr As Long, path As String
    If (Told And IIf(Own, 1, 2)) <> 0 Then Exit Sub
    If FindResourceW(SysInstance(), IIf(Own, 1, 2), StrPtr("TYPELIB")) = 0 Then Exit Sub
    If Told = 0 Then
        Table(0) = AddressOf MakerQuery: Table(1) = AddressOf MakerCount: Table(2) = AddressOf MakerCount
        Table(3) = AddressOf MakerProxy: Table(4) = AddressOf MakerStub
        This1(0) = VarPtr(Table(0))
    End If
    Told = Told Or IIf(Own, 1, 2)
    ' (a class of this process alone: any GUID will do that nobody else has)
    id.Lo = VarPtr(Table(0)): id.Hi = &H5542455F50524F58^
    hr = CoRegisterClassObject(VarPtr(id), VarPtr(This1(0)), 1, 1, VarPtr(cookie))       ' CLSCTX_INPROC_SERVER, REGCLS_MULTIPLEUSE
    path = SysExePath()
    k = IIf(Own, 1, 2)
    Do While FindResourceW(SysInstance(), k, StrPtr("TYPELIB")) <> 0
        If LoadTypeLibEx(StrPtr(path & "\" & k), 2, VarPtr(lib)) >= 0 Then Learn lib, VarPtr(id): ObjRelease lib
        If Own Then Exit Do
        k = k + 1
    Loop
End Sub

Private Sub Learn(ByVal Lib1 As LongLong, ByVal Clsid As LongLong)
    Dim i As Long, info As LongLong, attr As LongLong, kind As Long, flags As Long, other As LongLong, ref As Long, id As Guid, plain As Guid, hr As Long
    plain.Lo = &H20420^: plain.Hi = IID_TAIL                              ' what carries IDispatch
    For i = 0 To ComCall(Lib1, 3) - 1                                     ' ITypeLib.GetTypeInfoCount
        If ComCall(Lib1, 4, i, VarPtr(info)) >= 0 Then
            If ComCall(info, 3, VarPtr(attr)) >= 0 Then                   ' ITypeInfo.GetTypeAttr
                id.Lo = MemLongLong(attr): id.Hi = MemLongLong(attr + 8)
                kind = MemLong(attr + 44): flags = MemInteger(attr + 58)
                hr = ComCall(info, 19, attr)                             ' ReleaseTypeAttr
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
                        ReDim Preserve Known(0 To KnownCount * 3 + 2)
                        Known(KnownCount * 3) = id.Lo: Known(KnownCount * 3 + 1) = id.Hi: Known(KnownCount * 3 + 2) = other
                        KnownCount = KnownCount + 1
                        hr = CoRegisterPSClsid(VarPtr(id), Clsid)
                    End If
                End If
            End If
            ObjRelease info
        End If
    Next
End Sub

Private Function InfoOf(ByVal Iid As LongLong) As LongLong
    Dim k As Long
    For k = 0 To KnownCount - 1
        If Known(3 * k) = MemLongLong(Iid) And Known(3 * k + 1) = MemLongLong(Iid + 8) Then InfoOf = Known(3 * k + 2): Exit Function
    Next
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
