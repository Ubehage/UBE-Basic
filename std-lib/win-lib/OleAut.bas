Attribute VB_Name = "OleAut"
' What Windows has for COM (SysCom, SysServe): the thread's apartment, classes by name, texts, VARIANTs and arrays, errors, the registry.
' lin-lib has a module with the same procedures.
Option Explicit

Public Declare Function SysAllocStringByteLen Lib "oleaut32" (ByVal psz As LongPtr, ByVal ByteLen As Long) As LongPtr
Public Declare Sub SysFreeString Lib "oleaut32" (ByVal bstrString As LongPtr)
Public Declare Function SysStringByteLen Lib "oleaut32" (ByVal bstr As LongPtr) As Long
Public Declare Function VariantClear Lib "oleaut32" (ByVal pvarg As LongPtr) As Long
Public Declare Function VariantCopyInd Lib "oleaut32" (ByVal pvarDest As LongPtr, ByVal pvargSrc As LongPtr) As Long
Public Declare Function SafeArrayCreateEx Lib "oleaut32" (ByVal vt As Integer, ByVal cDims As Long, ByVal rgsabound As LongPtr, ByVal pvExtra As LongPtr) As LongPtr
Public Declare Function SafeArrayCreate Lib "oleaut32" (ByVal vt As Integer, ByVal cDims As Long, ByVal rgsabound As LongPtr) As LongPtr
Public Declare Function SafeArrayDestroy Lib "oleaut32" (ByVal psa As LongPtr) As Long

Private Declare Function CoInitializeEx Lib "ole32" (ByVal pvReserved As LongPtr, ByVal dwCoInit As Long) As Long
Private Declare Function CoTaskMemAlloc Lib "ole32" (ByVal cb As LongPtr) As LongPtr
Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)
Private Declare Function OleCreatePropertyFrame Lib "oleaut32" (ByVal hwndOwner As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpszCaption As LongPtr, _
    ByVal cObjects As Long, ByVal ppUnk As LongPtr, ByVal cPages As Long, ByVal pPageClsID As LongPtr, ByVal lcid As Long, ByVal dwReserved As Long, _
    ByVal pvReserved As LongPtr) As Long
Private Declare Function CoIncrementMTAUsage Lib "ole32" (ByVal pCookie As LongPtr) As Long
Private Declare Sub CoUninitialize Lib "ole32" ()
Private Declare Function CLSIDFromProgIDEx Lib "ole32" (ByVal lpszProgID As LongPtr, ByVal lpclsid As LongPtr) As Long
Private Declare Function CoCreateInstance Lib "ole32" (ByVal rclsid As LongPtr, ByVal pUnkOuter As LongPtr, ByVal dwClsContext As Long, _
    ByVal riid As LongPtr, ByVal ppv As LongPtr) As Long
Private Declare Function CoGetClassObject Lib "ole32" (ByVal rclsid As LongPtr, ByVal dwClsContext As Long, ByVal pvReserved As LongPtr, _
    ByVal riid As LongPtr, ByVal ppv As LongPtr) As Long
Private Declare Function CoCreateInstanceEx Lib "ole32" (ByVal rclsid As LongPtr, ByVal pUnkOuter As LongPtr, ByVal dwClsCtx As Long, _
    ByVal pServerInfo As LongPtr, ByVal dwCount As Long, ByVal pResults As LongPtr) As Long
Private Declare Function GetActiveObject Lib "oleaut32" (ByVal rclsid As LongPtr, ByVal pvReserved As LongPtr, ByVal ppunk As LongPtr) As Long
Private Declare Function CreateBindCtx Lib "ole32" (ByVal reserved As Long, ByVal ppbc As LongPtr) As Long
Private Declare Function MkParseDisplayName Lib "ole32" (ByVal pbc As LongPtr, ByVal szUserName As LongPtr, ByVal pchEaten As LongPtr, _
    ByVal ppmk As LongPtr) As Long
Private Declare Function BindMoniker Lib "ole32" (ByVal pmk As LongPtr, ByVal grfOpt As Long, ByVal iidResult As LongPtr, ByVal ppvResult As LongPtr) As Long
Private Declare Function CreateErrorInfo Lib "oleaut32" (ByVal pperrinfo As LongPtr) As Long
Private Declare Function SetErrorInfo Lib "oleaut32" (ByVal dwReserved As Long, ByVal perrinfo As LongPtr) As Long
Private Declare Function GetErrorInfo Lib "oleaut32" (ByVal dwReserved As Long, ByVal pperrinfo As LongPtr) As Long
Private Declare Function LoadRegTypeLib Lib "oleaut32" (ByVal rguid As LongPtr, ByVal wVerMajor As Integer, ByVal wVerMinor As Integer, ByVal lcid As Long, _
    ByVal pptlib As LongPtr) As Long
Private Declare Function DispGetIDsOfNames Lib "oleaut32" (ByVal ptinfo As LongPtr, ByVal rgszNames As LongPtr, ByVal cNames As Long, ByVal rgdispid As LongPtr) As Long
Private Declare Function DispInvoke Lib "oleaut32" (ByVal this As LongPtr, ByVal ptinfo As LongPtr, ByVal dispidMember As Long, ByVal wFlags As Integer, _
    ByVal pparams As LongPtr, ByVal pvarResult As LongPtr, ByVal pexcepinfo As LongPtr, ByVal puArgErr As LongPtr) As Long
Private Declare Function LoadTypeLibEx Lib "oleaut32" (ByVal szFile As LongPtr, ByVal regkind As Long, ByVal pptlib As LongPtr) As Long
Private Declare Function RegisterTypeLib Lib "oleaut32" (ByVal ptlib As LongPtr, ByVal szFullPath As LongPtr, ByVal szHelpDir As LongPtr) As Long
Private Declare Function UnRegisterTypeLib Lib "oleaut32" (ByVal libID As LongPtr, ByVal wVerMajor As Integer, ByVal wVerMinor As Integer, _
    ByVal lcid As Long, ByVal syskind As Long) As Long
Private Declare Function RegisterTypeLibForUser Lib "oleaut32" (ByVal ptlib As LongPtr, ByVal szFullPath As LongPtr, ByVal szHelpDir As LongPtr) As Long
Private Declare Function UnRegisterTypeLibForUser Lib "oleaut32" (ByVal libID As LongPtr, ByVal wVerMajor As Integer, ByVal wVerMinor As Integer, _
    ByVal lcid As Long, ByVal syskind As Long) As Long
Private Declare Function RegCreateKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal Reserved As Long, _
    ByVal lpClass As LongPtr, ByVal dwOptions As Long, ByVal samDesired As Long, ByVal lpSecurityAttributes As LongPtr, _
    ByVal phkResult As LongPtr, ByVal lpdwDisposition As LongPtr) As Long
Private Declare Function RegSetValueExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal Reserved As Long, _
    ByVal dwType As Long, ByVal lpData As LongPtr, ByVal cbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long
Private Declare Function RegGetValueW Lib "advapi32" (ByVal hkey As LongPtr, ByVal lpSubKey As LongPtr, ByVal lpValue As LongPtr, ByVal dwFlags As Long, _
    ByVal pdwType As LongPtr, ByVal pvData As LongPtr, ByVal pcbData As LongPtr) As Long
Private Declare Function RegDeleteKeyValueW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal lpValueName As LongPtr) As Long
Private Declare Function RegDeleteTreeW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr) As Long
Private Declare Function UnregisterClassW Lib "user32" (ByVal lpClassName As LongPtr, ByVal hInstance As LongPtr) As Long
Private Declare Function FormatMessageW Lib "kernel32" (ByVal dwFlags As Long, ByVal lpSource As LongPtr, ByVal dwMessageId As Long, _
    ByVal dwLanguageId As Long, ByVal lpBuffer As LongPtr, ByVal nSize As Long, ByVal Arguments As LongPtr) As Long
Private Declare Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare Function OleInitialize Lib "ole32" (ByVal pvReserved As LongPtr) As Long
Private Declare Function CreateILockBytesOnHGlobal Lib "ole32" (ByVal hGlobal As LongPtr, ByVal fDeleteOnRelease As Long, ByVal pplkbyt As LongPtr) As Long
Private Declare Function StgCreateDocfileOnILockBytes Lib "ole32" (ByVal plkbyt As LongPtr, ByVal grfMode As Long, ByVal reserved As Long, _
    ByVal ppstgOpen As LongPtr) As Long
Private Declare Function StgOpenStorageOnILockBytes Lib "ole32" (ByVal plkbyt As LongPtr, ByVal pstgPriority As LongPtr, ByVal grfMode As Long, _
    ByVal snbExclude As LongPtr, ByVal reserved As Long, ByVal ppstgOpen As LongPtr) As Long
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal hGlobal As LongPtr, ByVal fDeleteOnRelease As Long, ByVal ppstm As LongPtr) As Long
Private Declare Function OleCreatePictureIndirect Lib "oleaut32" (ByVal lpPictDesc As LongPtr, ByVal riid As LongPtr, ByVal fOwn As Long, _
    ByVal lplpvObj As LongPtr) As Long
Private Declare Function OleLoadPicture Lib "oleaut32" (ByVal lpstream As LongPtr, ByVal lSize As Long, ByVal fRunmode As Long, _
    ByVal riid As LongPtr, ByVal lplpvObj As LongPtr) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function EnumThreadWindows Lib "user32" (ByVal dwThreadId As Long, ByVal lpfn As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function GetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function EnableWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal bEnable As Long) As Long
Private Declare Function GetComputerNameW Lib "kernel32" (ByVal lpBuffer As LongPtr, ByVal nSize As LongPtr) As Long

Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, _
    ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, _
    ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, ByVal lpStartupInfo As LongPtr, ByVal lpProcessInformation As LongPtr) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal lpExitCode As LongPtr) As Long
Private Declare Function CreateMutexW Lib "kernel32" (ByVal lpMutexAttributes As LongPtr, ByVal bInitialOwner As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function ReleaseMutex Lib "kernel32" (ByVal hMutex As LongPtr) As Long

Private Const HKEY_LOCAL_MACHINE As LongLong = -2147483646^
Private Const HKEY_CURRENT_USER As LongLong = -2147483647^
Private Const SELFREG_E_CLASS As Long = &H80040201
Private Const MOST_OTHERS As Long = 250
Private Const IID_TAIL As LongLong = &H46000000000000C0^

Private ThreadsUsed As Long        ' not 0 once the free apartment is there (two threads at once may both make it: that does no harm)
Private OwnLib As LongLong         ' the description of the component, once it was needed

' ---------------------------------------------------------------- what an ActiveX control on a form needs

' Whether a drawing context of one module can be used by another: ActiveX controls without a window.
Public Function OleDcShared() As Boolean
    OleDcShared = True
End Function

' (its clipboard, and dragging)
Public Sub OleWindows()
    Dim k As Long
    OleStart
    If ProjectCarried Then OleApart
    k = OleInitialize(0)
    If ProjectCarried Then PartHere
End Sub

' A stream with the N bytes at P, and at its start; 0: there is none.
Public Function OleStream(ByVal P As LongLong, ByVal N As LongLong) As LongLong
    If CreateStreamOnHGlobal(0, 1, VarPtr(OleStream)) < 0 Then OleStream = 0: Exit Function
    If ComCall(OleStream, 4, P, CLng(N), 0) >= 0 Then If ComCall(OleStream, 5, 0, 0, 0) >= 0 Then Exit Function
    ObjRelease OleStream
    OleStream = 0
End Function

' The storage that the N bytes at P are, or (N 0) a new one.
Public Function OleStorage(ByVal P As LongLong, ByVal N As LongLong) As LongLong
    Dim b As LongLong, hr As Long
    If CreateILockBytesOnHGlobal(0, 1, VarPtr(b)) < 0 Then Exit Function
    If N = 0 Then
        hr = StgCreateDocfileOnILockBytes(b, &H1012, 0, VarPtr(OleStorage))       ' STGM_CREATE, STGM_SHARE_EXCLUSIVE, STGM_READWRITE
    Else
        hr = ComCall(b, 4, 0, P, CLng(N), 0)
        If hr >= 0 Then hr = StgOpenStorageOnILockBytes(b, 0, &H12, 0, 0, VarPtr(OleStorage))
    End If
    ObjRelease b
    If hr < 0 Then OleStorage = 0
End Function

' ---------------------------------------------------------------- pictures

Private Const PICTURE_TAIL As LongLong = &HAB0C3000AA00BB8B^

' Windows' picture (its IPictureDisp, counted) of the N bytes of a picture file at P (0: one without an image), 0: there is none.
Public Function OlePictureOut(ByVal P As LongLong, ByVal N As LongLong) As LongLong
    Dim s As LongLong, id(0 To 1) As LongLong, d(0 To 5) As Long
    id(0) = &H101ABF327BF80981^: id(1) = PICTURE_TAIL
    If N = 0 Then
        d(0) = 24                           ' PICTDESC: PICTYPE_NONE
        If OleCreatePictureIndirect(VarPtr(d(0)), VarPtr(id(0)), 1, VarPtr(OlePictureOut)) < 0 Then OlePictureOut = 0
        Exit Function
    End If
    If CreateStreamOnHGlobal(0, 1, VarPtr(s)) < 0 Then Exit Function
    If ComCall(s, 4, P, N, 0) >= 0 Then
        If ComCall(s, 5, 0, 0, 0) >= 0 Then If OleLoadPicture(s, N, 0, VarPtr(id(0)), VarPtr(OlePictureOut)) < 0 Then OlePictureOut = 0
    End If
    ObjRelease s
End Function

' The file of the picture Obj; B(0 To 0) for one without an image. False: it is no picture.
Public Function OlePictureIn(ByVal Obj As LongLong, B() As Byte) As Boolean
    Dim s As LongLong, id(0 To 1) As LongLong, i As LongLong, kind As Integer, n As Long, got As Long
    id(0) = &H101ABF327BF80980^: id(1) = PICTURE_TAIL
    If ComCall(Obj, 0, VarPtr(id(0)), VarPtr(i)) < 0 Then Exit Function
    ReDim B(0 To 0)
    OlePictureIn = True
    If ComCall(i, 5, VarPtr(kind)) >= 0 And kind > 0 Then
        If CreateStreamOnHGlobal(0, 1, VarPtr(s)) >= 0 Then
            If ComCall(i, 15, s, 1, VarPtr(n)) >= 0 And n > 0 Then
                ReDim B(0 To n - 1)
                If ComCall(s, 5, 0, 0, 0) >= 0 Then If ComCall(s, 3, VarPtr(B(0)), n, VarPtr(got)) < 0 Then ReDim B(0 To 0)
            End If
            ObjRelease s
        End If
    End If
    ObjRelease i
End Function

' ---------------------------------------------------------------- the thread and COM

' COM wants to be told by the threads that use it. The program's first thread is one of the kind that windows need (a "single-threaded
' apartment"), all others share the free one, which stays until the program ends.
Public Sub OleStart()
    Dim w As Long, hr As Long, cookie As LongLong
    w = MemLong(ThreadBlock + TB_COM)
    If (w And 1) <> 0 Then Exit Sub
    OthersAtModal = AddressOf OthersWait
    MemLong(ThreadBlock + TB_COM) = w Or 1
    If (w And 2) <> 0 Then
        hr = CoInitializeEx(0, 2)
        ComAtEnd = AddressOf ComEnd
        If ServeObjects = 0 Then WaitsReady                               ' (a DLL leaves that to its host)
    End If
    ' (the mark comes last: another thread that sees it goes on at once)
    If AtomicAdd(ThreadsUsed, 0) = 0 Then hr = CoIncrementMTAUsage(VarPtr(cookie)): AtomicAdd ThreadsUsed, 1
    ProxiesReady False
    If ProjectCarried Then
        CrossProc = AddressOf CrossObjects
        ComDoor = AddressOf CallDoor
        ' (the free apartment has every thread without being told, but COM finds what ProxiesHere gives it only for one that did tell)
        If CarryWindows <> 0 Then
            HomeApart
        ElseIf (w And 2) = 0 Then
            If ProxiesKnown() Then If CoInitializeEx(0, 0) >= 0 Then MemLong(ThreadBlock + TB_COM) = w Or 5
        End If
        CarryCom
        PartHere
    End If
End Sub

' This thread ends, or is to have windows: it is counted no more among those of the free apartment.
Public Sub OleApart()
    Dim w As Long
    w = MemLong(ThreadBlock + TB_COM)
    If (w And 4) = 0 Then Exit Sub
    MemLong(ThreadBlock + TB_COM) = w - 4
    CoUninitialize
End Sub

' At the end of the program (Runtime.ComAtEnd holds its address): the first thread leaves COM, which lets go what the program still
' holds of other programs, so that they can end too. Called as a C function by ObjDefault, whose first argument is the thread's block.
Public Function ComEnd(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    If MemLong(Block + TB_COM) = 3 Then CoUninitialize
End Function

' ---------------------------------------------------------------- classes and their objects
' What is a Long here is the HRESULT. An object that comes out is counted.

' The CLSID of the registered class called Class, to Id.
Public Function OleClassId(ByVal Class As String, ByVal Id As LongLong) As Long
    OleClassId = CLSIDFromProgIDEx(StrPtr(Class), Id)
End Function

' A new object of the registered class Clsid.
Public Function OleCreate(ByVal Clsid As LongLong, ByVal Out As LongLong) As Long
    If [@Others](0) Then Exit Function
    Dim g As Guid
    g.Hi = IID_TAIL
    OleCreate = CoCreateInstance(Clsid, 0, 5, VarPtr(g), Out)
End Function

' The object of the class Clsid that a running program shows.
Public Function OleActive(ByVal Clsid As LongLong, ByVal Out As LongLong) As Long
    If [@Others](0) Then Exit Function
    OleActive = GetActiveObject(Clsid, 0, Out)
End Function

' A new object of the class called Class on the computer Server.
Public Function OleCreateThere(ByVal Class As String, ByVal Server As String, ByRef Obj As LongLong) As Long
    If [@Others](0) Then Exit Function
    Dim id As Guid, g As Guid, info As Trouble, q(0 To 2) As LongLong
    If CLSIDFromProgIDEx(StrPtr(Class), VarPtr(id)) < 0 Then RaiseNumber 463
    info.Source = StrPtr(Server)         ' a COSERVERINFO is smaller than a Trouble, and its name is at the same place
    g.Hi = IID_TAIL
    q(0) = VarPtr(g)                     ' MULTI_QI
    OleCreateThere = CoCreateInstanceEx(VarPtr(id), 0, 16, VarPtr(info), 1, VarPtr(q(0)))
    If OleCreateThere >= 0 Then OleCreateThere = MemLong(VarPtr(q(2)))
    Obj = q(1)
End Function

' The object that the text Name names (a moniker, a file).
Public Function OleBind(ByVal Name As String, ByRef Obj As LongLong) As Long
    If [@Others](0) Then Exit Function
    Dim bc As LongLong, mk As LongLong, eaten As LongLong, g As Guid
    OleBind = CreateBindCtx(0, VarPtr(bc))
    If OleBind < 0 Then Exit Function
    OleBind = MkParseDisplayName(bc, StrPtr(Name), VarPtr(eaten), VarPtr(mk))
    ObjRelease bc
    If OleBind < 0 Then Exit Function
    g.Hi = IID_TAIL
    OleBind = BindMoniker(mk, 0, VarPtr(g), VarPtr(Obj))
    ObjRelease mk
End Function

' The component in the file File beside the program, 0: it is not there. (Other DLLs are not loaded.)
Public Function OleOpen(ByVal File As String) As LongLong
    If [@Others](0) Then Exit Function
    Dim path As String
    If LCase$(Right$(File, 4)) <> ".dll" And LCase$(Right$(File, 4)) <> ".ocx" Then Exit Function
    path = SysExePath()
    If ProjectLive <> 0 Then path = LiveFolder
    path = Left$(path, InStrRev(path, "\")) & File
#If DebugBuild Then
    If DebugPartAt(File) <> "" Then path = DebugPartAt(File)
#End If
    If GetFileAttributesW(StrPtr(path)) <> -1 Then OleOpen = LoadLibraryW(StrPtr(path))
End Function

#If DebugBuild Then
Private Declare Function WaitForInputIdle Lib "user32" (ByVal hProcess As LongPtr, ByVal dwMilliseconds As Long) As Long
Private ServersStarted As String             ' in a debug build: "|file|" of those this program has started
#End If

' The ActiveX EXE File beside the program, whose class Clsid, or the one called Class, is wanted: started when it does not run yet, gives its
' class factory. &H80040154: there is no such program or class. One that is just ending is waited for, and started anew. Of several threads and programs that want
' it at once one starts it, the others wait for that: a second one would run for nobody.
Public Function OleServer(ByVal File As String, ByVal Class As String, ByVal Clsid As LongLong, ByRef Factory As LongLong) As Long
    If [@Others](0) Then Exit Function
    Dim path As String, id As Guid, g As Guid, h(0 To 2) As LongLong, si(0 To 12) As LongLong, line As String, since As LongLong, code As Long, hr As Long, follow As Boolean, turn As LongLong, mine As Boolean, starts As Long
    OleServer = &H80040154
    path = SysExePath()
    If ProjectLive <> 0 Then path = LiveFolder
    If StrComp(Mid$(path, InStrRev(path, "\") + 1), File, vbTextCompare) = 0 Then Exit Function      ' (itself)
    path = Left$(path, InStrRev(path, "\")) & File
    If GetFileAttributesW(StrPtr(path)) = -1 Then Exit Function
    If Class <> "" Then
        If Not ClassIn(path, Class, VarPtr(id)) Then Exit Function
        Clsid = VarPtr(id)
    End If
    ProxiesFrom path
    g.Lo = 1: g.Hi = IID_TAIL
#If DebugBuild Then
    ' (a debugger can only follow what this program has started itself: Windows would start it without the debugger's name)
    follow = (Environ$("UBE_DEBUG") <> "" And InStr(ServersStarted, "|" & LCase$(File) & "|") = 0)
#End If
    If Not follow Then
        hr = CoGetClassObject(Clsid, 4, 0, VarPtr(g), VarPtr(Factory))        ' (it runs already, or is registered)
        If hr >= 0 Then OleServer = hr: Exit Function
    End If
    line = "Local\UBE starts " & Right$(Replace(LCase$(path), "\", "/"), 200)
    turn = CreateMutexW(0, 0, StrPtr(line))
    line = """" & path & """ -Embedding"
    si(0) = 104
    since = SysMilliseconds()
    hr = &H80040154
    Do
        If Not mine Then
            code = WaitForSingleObject(turn, 10)
            mine = (code <> 258)                                              ' WAIT_TIMEOUT
        ElseIf h(0) = 0 Then
            If CreateProcessW(StrPtr(path), StrPtr(line), 0, 0, 0, 0, 0, 0, VarPtr(si(0)), VarPtr(h(0))) = 0 Then h(0) = 0: Exit Do
            code = CloseHandle(h(1))
            starts = starts + 1
#If DebugBuild Then
            If follow Then
                ' (it may stand in a break for as long as the user likes)
                ServersStarted = ServersStarted & "|" & LCase$(File) & "|"
                Do While WaitForInputIdle(h(0), 100) = 258
                Loop
                follow = False
            End If
#End If
        ElseIf WaitForSingleObject(h(0), 10) = 0 Then                         ' (its Main must be done first)
            ' (it may have worked for somebody else and be done with that; but not when it failed)
            If GetExitCodeProcess(h(0), VarPtr(code)) = 0 Then code = 1
            If code <> 0 Or starts = 3 Then hr = &H80080005: Exit Do          ' CO_E_SERVER_EXEC_FAILURE
            code = CloseHandle(h(0))
            h(0) = 0
        End If
#If DebugBuild Then
        If Not follow Then hr = CoGetClassObject(Clsid, 4, 0, VarPtr(g), VarPtr(Factory))
#Else
        hr = CoGetClassObject(Clsid, 4, 0, VarPtr(g), VarPtr(Factory))
#End If
        If hr <> &H80040154 Then If Not ComIsGone(hr) Then Exit Do
    Loop Until SysMilliseconds() - since > 120000
    If mine Then code = ReleaseMutex(turn)
    code = CloseHandle(turn)
    If h(0) <> 0 Then code = CloseHandle(h(0))
    If hr = &H80040154 And starts > 0 Then hr = &H80080005
    OleServer = hr
End Function

' The type library in the file Path has the class called Class ("library.class"), whose CLSID goes to Id.
Private Function ClassIn(ByVal Path As String, ByVal Class As String, ByVal Id As LongLong) As Boolean
    Dim lib As LongLong, i As Long, kind As Long, info As LongLong, attr As LongLong, b As LongLong, s As String, hr As Long
    If LoadTypeLibEx(StrPtr(Path), 2, VarPtr(lib)) < 0 Then Exit Function
    If ComCall(lib, 9, -1, VarPtr(b), 0, 0, 0) >= 0 Then
        s = StrTake(OwnText(b)): SysFreeString b
        If StrComp(s, Left$(Class, InStr(Class, ".") - 1), vbTextCompare) = 0 Then
            For i = 0 To ComCall(lib, 3) - 1
                hr = ComCall(lib, 5, i, VarPtr(kind))
                If kind = 5 Then                                          ' TKIND_COCLASS
                    hr = ComCall(lib, 9, i, VarPtr(b), 0, 0, 0)
                    s = StrTake(OwnText(b)): SysFreeString b
                    If StrComp(s, Mid$(Class, InStr(Class, ".") + 1), vbTextCompare) = 0 Then
                        If ComCall(lib, 4, i, VarPtr(info)) >= 0 Then
                            If ComCall(info, 3, VarPtr(attr)) >= 0 Then
                                MemCopy Id, attr, 16
                                ' (TYPEFLAG_FCANCREATE)
                                ClassIn = (MemInteger(attr + 58) And 2) <> 0
                                hr = ComCall(info, 19, attr)
                            End If
                            ObjRelease info
                        End If
                        Exit For
                    End If
                End If
            Next
        End If
    End If
    ObjRelease lib
End Function

Public Function OleComputer() As String
    Dim b As String, n As Long
    n = 256
    b = Space$(n)
    If GetComputerNameW(StrPtr(b), VarPtr(n)) <> 0 Then OleComputer = Left$(b, n)
End Function

' The class factory of the class Clsid as the interface Iid.
Public Function OleFactory(ByVal Clsid As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    If [@Others](0) Then Exit Function
    OleFactory = CoGetClassObject(Clsid, 5, 0, Iid, Out)
End Function

' The license key that this PC has for the license Id (Licensing.bas), "" when it has none.
Public Function OleLicense(ByVal Id As String) As String
    Dim n As Long
    n = 1024
    OleLicense = Space$(512)
    If RegGetValueW(-2147483648^, StrPtr("Licenses\" & Id), 0, 2, 0, StrPtr(OleLicense), VarPtr(n)) = 0 Then OleLicense = Left$(OleLicense, n \ 2 - 1) Else OleLicense = ""
End Function

' ---------------------------------------------------------------- errors

' Windows' text for an error, "" when it has none.
Public Function OleErrorText(ByVal Code As Long) As String
    Dim b As String, n As Long
    b = Space$(1000)
    n = FormatMessageW(&H1200, 0, Code, 0, StrPtr(b), 1000, 0)
    ' (without the line end that Windows puts after it)
    Do While n > 0
        If AscW(Mid$(b, n, 1)) > 32 Then Exit Do
        n = n - 1
    Loop
    OleErrorText = Left$(b, n)
End Function

' What the object Obj, whose member of the interface Iid failed, says about that: into the EXCEPINFO E. False: nothing.
Public Function OleErrorOf(ByVal Obj As LongLong, ByVal IidLo As LongLong, ByVal IidHi As LongLong, ByVal E As LongLong) As Boolean
    Dim g As Guid, p As LongLong, n As Long
    g.Lo = &H101B548FDF0B3D60^: g.Hi = &H19D12B2B0008658E^          ' ISupportErrorInfo
    If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) < 0 Then Exit Function
    g.Lo = IidLo: g.Hi = IidHi
    n = ComCall(p, 3, VarPtr(g))
    ObjRelease p
    If n <> 0 Then Exit Function
    p = 0
    If GetErrorInfo(0, VarPtr(p)) <> 0 Or p = 0 Then Exit Function
    n = ComCall(p, 4, E + 8)
    n = ComCall(p, 5, E + 16)
    n = ComCall(p, 6, E + 24)
    n = ComCall(p, 7, E + 32)
    ObjRelease p
    OleErrorOf = True
End Function

' The other side of it: the thread's error is what a member of the interface Iid gives.
Public Sub OleTellError(ByVal IidLo As LongLong, ByVal IidHi As LongLong)
    Dim g As Guid, p As LongLong, q As LongLong, hr As Long, s As String, b As LongLong
    If CreateErrorInfo(VarPtr(p)) < 0 Then Exit Sub
    g.Lo = IidLo: g.Hi = IidHi
    hr = ComCall(p, 3, VarPtr(g))
    s = ErrSource(): b = NewText(StrPtr(s)): hr = ComCall(p, 4, b): SysFreeString b
    s = ErrDescription(): b = NewText(StrPtr(s)): hr = ComCall(p, 5, b): SysFreeString b
    s = ErrHelpFile(): b = NewText(StrPtr(s)): hr = ComCall(p, 6, b): SysFreeString b
    hr = ComCall(p, 7, ErrHelpContext())
    g.Lo = &H101B547D1CF2B120^: g.Hi = &H19D12B2B0008658E^          ' IErrorInfo
    If ComCall(p, 0, VarPtr(g), VarPtr(q)) >= 0 Then hr = SetErrorInfo(0, q): ObjRelease q
    ObjRelease p
End Sub

' A question of UBE's own that an object is asked (both halves of the IID are Question): only Linux has one.
Public Function OleAnswer(ByVal Question As LongLong, ByVal Out As LongLong) As Boolean
End Function

' ---------------------------------------------------------------- descriptions of interfaces

' The description (ITypeInfo) of the interface with the class info Ci (ClassGen.WriteFace), counted; 0: there is none.
Public Function OleFaceInfo(ByVal Ci As LongLong) As LongLong
    Dim tl As LongLong, v As LongLong
    If MemLongLong(Ci + 112) <> 0 Then
        tl = OwnLibrary()
        If tl <> 0 Then If ComCall(tl, 6, Ci + 64, VarPtr(OleFaceInfo)) < 0 Then OleFaceInfo = 0
        Exit Function
    End If
    v = MemLongLong(Ci + 104)
    If LoadRegTypeLib(Ci + 88, v \ 65536, v And 65535, 0, VarPtr(tl)) < 0 Then Exit Function
    If ComCall(tl, 6, Ci + 64, VarPtr(OleFaceInfo)) < 0 Then OleFaceInfo = 0
    ObjRelease tl
End Function

' The same of the component's class Clsid. (Events: lin-lib needs them.)
Public Function OleClassInfo(ByVal Clsid As LongLong, ByVal Events As String, ByVal Out As LongLong) As Long
    Dim tl As LongLong
    tl = OwnLibrary()
    If tl = 0 Then OleClassInfo = &H80004001 Else OleClassInfo = ComCall(tl, 6, Clsid, Out)
End Function

' IDispatch by the description Info.
Public Function OleIds(ByVal Info As LongLong, ByVal Names As LongLong, ByVal Count As Long, ByVal Ids As LongLong) As Long
    OleIds = DispGetIDsOfNames(Info, Names, Count, Ids)
End Function

Public Function OleInvoke(ByVal This As LongLong, ByVal Info As LongLong, ByVal Id As Long, ByVal Flags As Long, ByVal Params As LongLong, _
    ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    OleInvoke = DispInvoke(This, Info, Id, Flags And &HF&, Params, Result, Trouble1, WrongAt)
End Function

' The component's own description (not counted), 0: it could not be read.
Private Function OwnLibrary() As LongLong
    Dim p As LongLong, was As LongLong
    OwnLibrary = AtomicAdd(OwnLib, 0)
    If OwnLibrary <> 0 Then Exit Function
    If LoadTypeLibEx(StrPtr(SysExePath()), 2, VarPtr(p)) < 0 Then Exit Function
    was = AtomicCompareExchange(OwnLib, p, 0)
    If was <> 0 Then ObjRelease p: p = was
    OwnLibrary = p
End Function

' ---------------------------------------------------------------- windows of others on the thread

' Runtime.OthersAtModal: B is where the ones that were disabled are remembered (their count, then their handles).
Public Function OthersWait(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim p As LongLong, k As Long, rc As Long
    If A = 1 Then
        If MemLongLong(B) <> 0 Then Exit Function
        p = MemAlloc(8 * MOST_OTHERS + 8)
        MemLongLong(B) = p
        rc = EnumThreadWindows(SysThreadId(), AddressOf OtherWindow, p)
        For k = 1 To MemLongLong(p)
            rc = EnableWindow(MemLongLong(p + 8 * k), 0)
        Next
    Else
        p = MemLongLong(B)
        If p = 0 Then Exit Function
        MemLongLong(B) = 0
        For k = 1 To MemLongLong(p)
            If IsWindow(MemLongLong(p + 8 * k)) <> 0 Then rc = EnableWindow(MemLongLong(p + 8 * k), 1)
        Next
        MemFree p
    End If
End Function

Public Function OtherWindow(ByVal hWnd As LongPtr, ByVal List As LongPtr) As Long
    OtherWindow = 1
    If GetWindowLongPtrW(hWnd, -6) = SysInstance() Then Exit Function         ' GWLP_HINSTANCE
    If IsWindowVisible(hWnd) = 0 Or IsWindowEnabled(hWnd) = 0 Or MemLongLong(List) = MOST_OTHERS Then Exit Function
    MemLongLong(List) = MemLongLong(List) + 1
    MemLongLong(List + 8 * MemLongLong(List)) = hWnd
End Function

' ---------------------------------------------------------------- a component's stay in memory

' It is ready to be used.
Public Sub OleReady()
    OthersAtModal = AddressOf OthersWait
End Sub

' It may be unloaded: what is held of the system goes.
Public Sub OleForget()
    If OwnLib <> 0 Then ObjRelease AtomicExchange(OwnLib, 0)
End Sub

' It is unloaded (Ending 0), or the whole process ends.
Public Sub OleLeave(ByVal Ending As LongLong)
    Dim nm As Variant
    If Ending <> 0 Then Exit Sub
    For Each nm In Array("UBE.Form", "UBE.FormNoDC", "UBE.Main", "UBE.SysInfo")
        UnregisterClassW StrPtr(nm), SysInstance()
    Next
    SysLeave
End Sub

' ---------------------------------------------------------------- the registry

' The class Name ("library.class") with the CLSID Id into the registry (Wanted 1) or out of it; Lib: the GUID of its library. OneUser 1: only
' for the user. Lib1 "": it is not in the library. An error of Windows, 0: none.
Public Function OleRegisterClass(ByVal Name As String, ByVal Id As String, ByVal Lib1 As String, ByVal Wanted As Long, ByVal OneUser As Long) As Long
    Dim hr As Long, root As LongLong, top As String, rc As Long
    ' (not HKEY_CLASSES_ROOT: where the user has a class of the name already, that writes to the user's part)
    top = "Software\Classes\"
    If OneUser <> 0 Then root = HKEY_CURRENT_USER Else root = HKEY_LOCAL_MACHINE
    If Wanted = 0 Then
        hr = RegDeleteTreeW(root, StrPtr(top & Name))
        hr = RegDeleteTreeW(root, StrPtr(top & "CLSID\" & Id))
        Exit Function
    End If
    PutKey root, top & Name, "", Name, hr
    PutKey root, top & Name & "\Clsid", "", Id, hr
    Id = top & "CLSID\" & Id
    PutKey root, Id, "", Name, hr
    PutKey root, Id & "\ProgID", "", Name, hr
    PutKey root, Id & "\Programmable", "", "", hr
    If Lib1 <> "" Then PutKey root, Id & "\TypeLib", "", Lib1, hr
    PutKey root, Id & "\VERSION", "", "1.0", hr
    If ServeInstance = 0 Then
        PutKey root, Id & "\LocalServer32", "", """" & SysExePath() & """", hr
    Else
        PutKey root, Id & "\InprocServer32", "", SysExePath(), hr
        If ProjectHomes Then
            PutKey root, Id & "\InprocServer32", "ThreadingModel", "Apartment", hr
        Else
            ' (all threads share its variables: COM makes its objects on the program's first thread, and carries the calls of others there)
            rc = RegDeleteKeyValueW(root, StrPtr(Id & "\InprocServer32"), StrPtr("ThreadingModel"))
        End If
    End If
    If hr <> 0 Then OleRegisterClass = SELFREG_E_CLASS
End Function

' More of a class that is an ActiveX control. Misc: its OLEMISC_ flags, Image: the number of its bitmap or "".
Public Function OleRegisterControl(ByVal Id As String, ByVal Misc As String, ByVal Image As String, ByVal OneUser As Long) As Long
    Dim hr As Long, root As LongLong
    If OneUser <> 0 Then root = HKEY_CURRENT_USER Else root = HKEY_LOCAL_MACHINE
    Id = "Software\Classes\CLSID\" & Id
    PutKey root, Id & "\Control", "", "", hr
    PutKey root, Id & "\Implemented Categories\" & "{40FC6ED4-2438-11CF-A3DB-080036F12502}", "", "", hr       ' CATID_Control
    PutKey root, Id & "\MiscStatus", "", "0", hr
    PutKey root, Id & "\MiscStatus\1", "", Misc, hr
    If Image <> "" Then PutKey root, Id & "\ToolboxBitmap32", "", SysExePath() & ", " & Image, hr
    If hr <> 0 Then OleRegisterControl = SELFREG_E_CLASS
End Function

' The control Id has property pages: "Properties..." in the menu that a container makes of its verbs.
Public Sub OleRegisterVerb(ByVal Id As String, ByVal OneUser As Long)
    Dim hr As Long
    PutKey IIf(OneUser <> 0, HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE), "Software\Classes\CLSID\" & Id & "\Verb\1", "", "&Properties...,0,2", hr
End Sub

' ---------------------------------------------------------------- property pages

' Memory that whoever gets it frees with CoTaskMemFree.
Public Function OleRoom(ByVal Bytes As LongLong) As LongLong
    OleRoom = CoTaskMemAlloc(IIf(Bytes = 0, 1, Bytes))
End Function

' The name of the member Id of the object with the IDispatch at P, "": it has none.
Public Function OleMemberName(ByVal P As LongLong, ByVal Id As Long) As String
    Dim t As LongLong, s As LongLong
    If ComCall(P, 4, 0, SysTextLcid(), VarPtr(t)) < 0 Or t = 0 Then Exit Function
    If ComCall(t, 12, Id, VarPtr(s), 0, 0, 0) >= 0 Then OleMemberName = ComWide(s): SysFreeString s
    ObjRelease t
End Function

' Opens the property pages of the object at P in Windows' own dialog. 0: done, 1: it has none, else an error.
Public Function OlePages(ByVal P As LongLong, ByVal Owner As LongLong, ByVal Title As String) As Long
    Dim g As Guid, s As LongLong, list(0 To 1) As LongLong, u As LongLong
    OlePages = 1
    g.Lo = &H101ABAB4B196B28B^: g.Hi = &H071D3400AA009CB6^                ' ISpecifyPropertyPages
    If ComCall(P, 0, VarPtr(g), VarPtr(s)) < 0 Or s = 0 Then Exit Function
    If ComCall(s, 3, VarPtr(list(0))) >= 0 And list(1) <> 0 Then
        u = P
        If (list(0) And &HFFFFFFFF^) <> 0 Then OlePages = OleCreatePropertyFrame(Owner, 0, 0, StrPtr(Title), 1, VarPtr(u), list(0) And &HFFFFFFFF^, list(1), SysTextLcid(), 0, 0)
        CoTaskMemFree list(1)
    End If
    ObjRelease s
End Function

' The same for the library, whose GUID is at Id.
Public Function OleRegisterLibrary(ByVal Id As LongLong, ByVal Wanted As Long, ByVal OneUser As Long) As Long
    Dim path As String, lib As LongLong, hr As Long, attr As LongLong, major As Long, minor As Long
    path = SysExePath()
    OleRegisterLibrary = LoadTypeLibEx(StrPtr(path), 2, VarPtr(lib))
    If OleRegisterLibrary < 0 Then Exit Function
    If Wanted = 0 Then
        If ComCall(lib, 7, VarPtr(attr)) >= 0 Then                 ' ITypeLib.GetLibAttr
            major = MemInteger(attr + 24): minor = MemInteger(attr + 26)
            hr = ComCall(lib, 12, attr)                            ' ReleaseTLibAttr
            If OneUser <> 0 Then hr = UnRegisterTypeLibForUser(Id, major, minor, 0, 3) Else hr = UnRegisterTypeLib(Id, major, minor, 0, 3)
        End If
        ObjRelease lib
        Exit Function
    End If
    If OneUser <> 0 Then OleRegisterLibrary = RegisterTypeLibForUser(lib, StrPtr(path), 0) Else OleRegisterLibrary = RegisterTypeLib(lib, StrPtr(path), 0)
    ObjRelease lib
End Function

' The value Name of the key Path of Root becomes Text. Trouble1 is not 0 once one failed.
Private Sub PutKey(ByVal Root As LongLong, ByVal Path As String, ByVal Name As String, ByVal Text As String, ByRef Trouble1 As Long)
    Dim h As LongLong
    If Trouble1 <> 0 Then Exit Sub
    Trouble1 = RegCreateKeyExW(Root, StrPtr(Path), 0, 0, 0, &H20006, 0, VarPtr(h), 0)
    If Trouble1 <> 0 Then Exit Sub
    Text = Text & vbNullChar
    Trouble1 = RegSetValueExW(h, StrPtr(Name), 0, 1, StrPtr(Text), LenB(Text))
    RegCloseKey h
End Sub
