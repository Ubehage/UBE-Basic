Attribute VB_Name = "OleAut"
' What the COM of the library (SysCom, SysServe) needs of the system. Linux has no COM of its own: the only objects of others are those of
' UBE's components, .so files beside the program or where the system keeps its libraries. Texts, VARIANTs and arrays have the same form as
' on Windows; their memory is the C library's, so that one module can free what another made. win-lib has a module with the same procedures.
Option Explicit

Private Declare Function gethostname Lib "libc.so.6" (ByVal Buffer As LongPtr, ByVal Bytes As LongPtr) As Long

Private Const FADF_BSTR As Long = &H100
Private Const FADF_OBJECT As Long = &H400
Private Const FADF_VARIANT As Long = &H800
Private Const NOT_KNOWN As Long = &H80040154              ' REGDB_E_CLASSNOTREG
Private Const Q_ERROR As LongLong = &H726F727245656255^   ' the question of OleErrorOf

' The components that are loaded, for OleEnd.
Private Opened() As LongLong
Private OpenCount As Long
Private OpenLock As LongLong

' What this component's last failed call was about, for the thread that made it.
Private PerThread ToldAny As Boolean
Private PerThread ToldSource As String
Private PerThread ToldText As String
Private PerThread ToldFile As String
Private PerThread ToldContext As Long

Public Sub OleStart()
End Sub

' ---------------------------------------------------------------- texts: the address of the first character, 4 bytes before it the length

Public Function SysAllocStringByteLen(ByVal Source As LongLong, ByVal Bytes As Long) As LongLong
    Dim n As LongLong, p As LongLong
    n = Bytes And &HFFFFFFFF^
    p = SysAlloc(n + 18)                                  ' (in front 8 bytes, so that the text starts at a multiple of 8; two zero bytes after it)
    If p = 0 Then Exit Function
    MemLong(p + 4) = Bytes
    If Source <> 0 Then MemCopy p + 8, Source, n
    SysAllocStringByteLen = p + 8
End Function

Public Sub SysFreeString(ByVal Text As LongLong)
    If Text <> 0 Then SysFree Text - 8
End Sub

Public Function SysStringByteLen(ByVal Text As LongLong) As Long
    If Text <> 0 Then SysStringByteLen = MemLong(Text - 4)
End Function

' ---------------------------------------------------------------- VARIANTs

Public Function VariantClear(ByVal V As LongLong) As Long
    Dim t As Long, p As LongLong, hr As Long
    t = MemInteger(V) And &HFFFF&
    p = MemLongLong(V + 8)
    If (t And &H4000&) = 0 Then
        If t >= &H2000& Then
            hr = SafeArrayDestroy(p)
        ElseIf t = 8 Then
            SysFreeString p
        ElseIf t = 9 Or t = 13 Then
            If p <> 0 Then ObjRelease p
        End If
    End If
    MemInteger(V) = 0
End Function

' Dest (which holds nothing) becomes a copy of the value of Source, or of what that refers to.
Public Function VariantCopyInd(ByVal Dest As LongLong, ByVal Source As LongLong) As Long
    Dim t As Long, b(0 To 2) As LongLong
    t = MemInteger(Source) And &HFFFF&
    If (t And &H4000&) = 0 Then CopyVariant Dest, Source: Exit Function
    t = t And &HBFFF&
    If t = 12 Then
        ' (a reference to a VARIANT that is a reference itself: that one is the last)
        If (MemInteger(MemLongLong(Source + 8)) And &HFFFF&) = &H400C& Then VariantCopyInd = &H80070057: Exit Function
        VariantCopyInd = VariantCopyInd(Dest, MemLongLong(Source + 8))
        Exit Function
    End If
    If t = 14 Then MemCopy VarPtr(b(0)), MemLongLong(Source + 8), 16 Else MemCopy VarPtr(b(1)), MemLongLong(Source + 8), SizeOf(t)
    MemInteger(VarPtr(b(0))) = IIf(t > 32767, t - 65536, t)
    CopyVariant Dest, VarPtr(b(0))
End Function

Private Sub CopyVariant(ByVal Dest As LongLong, ByVal Source As LongLong)
    Dim t As Long, p As LongLong
    MemCopy Dest, Source, 24
    t = MemInteger(Source) And &HFFFF&
    p = MemLongLong(Source + 8)
    If p = 0 Then Exit Sub
    If t >= &H2000& And t < &H4000& Then
        MemLongLong(Dest + 8) = CopyArray(p, t And &HFFF&)
    ElseIf t = 8 Then
        MemLongLong(Dest + 8) = SysAllocStringByteLen(p, SysStringByteLen(p))
    ElseIf t = 9 Or t = 13 Then
        ObjAddRef p
    End If
End Sub

' The bytes of an element of type T.
Private Function SizeOf(ByVal T As Long) As Long
    Select Case T And &H3FFF&
    Case 2, 11, 18: SizeOf = 2
    Case 3, 4, 10, 19, 22, 23, 25: SizeOf = 4
    Case 16, 17: SizeOf = 1
    Case 14: SizeOf = 16
    Case 12: SizeOf = 24
    Case Else: SizeOf = 8
    End Select
End Function

' ---------------------------------------------------------------- arrays: SysDeclare of win-lib tells their form

' Bounds: 8 bytes for each dimension, the count and the lower bound.
Public Function SafeArrayCreate(ByVal T As Long, ByVal Dims As Long, ByVal Bounds As LongLong) As LongLong
    Dim p As LongLong, k As Long, n As LongLong, c As LongLong, f As Long
    n = SizeOf(T)
    For k = 0 To Dims - 1
        c = MemLong(Bounds + 8 * k) And &HFFFFFFFF^
        If c > 0 Then If n > 140737488355328^ \ c Then Exit Function      ' (more than there are addresses)
        n = n * c
    Next
    p = SysAlloc(24 + 8 * CLngLng(Dims))
    If p = 0 Then Exit Function
    MemLongLong(p + 16) = SysAlloc(n + 1)
    If MemLongLong(p + 16) = 0 Then SysFree p: Exit Function
    MemInteger(p) = Dims
    Select Case T
    Case 8: f = FADF_BSTR
    Case 9, 13: f = FADF_OBJECT
    Case 12: f = FADF_VARIANT
    End Select
    MemInteger(p + 2) = f
    MemLong(p + 4) = SizeOf(T)
    For k = 0 To Dims - 1
        MemLongLong(p + 24 + 8 * (Dims - 1 - k)) = MemLongLong(Bounds + 8 * k)
    Next
    SafeArrayCreate = p
End Function

Private Function CountOf(ByVal Array1 As LongLong) As LongLong
    Dim k As Long
    CountOf = 1
    For k = 0 To MemInteger(Array1) - 1
        CountOf = CountOf * (MemLong(Array1 + 24 + 8 * k) And &HFFFFFFFF^)
    Next
End Function

Public Function SafeArrayDestroy(ByVal Array1 As LongLong) As Long
    Dim f As Long, p As LongLong, k As LongLong, hr As Long
    If Array1 = 0 Then Exit Function
    f = MemInteger(Array1 + 2)
    p = MemLongLong(Array1 + 16)
    If p <> 0 And (f And (FADF_BSTR Or FADF_OBJECT Or FADF_VARIANT)) <> 0 Then
        For k = 0 To CountOf(Array1) - 1
            If (f And FADF_VARIANT) <> 0 Then
                hr = VariantClear(p + 24 * k)
            ElseIf (f And FADF_BSTR) <> 0 Then
                SysFreeString MemLongLong(p + 8 * k)
            Else
                If MemLongLong(p + 8 * k) <> 0 Then ObjRelease MemLongLong(p + 8 * k)
            End If
        Next
    End If
    SysFree p
    SysFree Array1
End Function

Private Function CopyArray(ByVal Array1 As LongLong, ByVal T As Long) As LongLong
    Dim b As LongLong, dims As Long, k As LongLong, src As LongLong, dst As LongLong
    dims = MemInteger(Array1)
    b = MemAlloc(8 * CLngLng(dims))
    For k = 0 To dims - 1
        MemLongLong(b + 8 * k) = MemLongLong(Array1 + 24 + 8 * (dims - 1 - k))
    Next
    CopyArray = SafeArrayCreate(T, dims, b)
    MemFree b
    If CopyArray = 0 Then RaiseNumber 7
    src = MemLongLong(Array1 + 16)
    dst = MemLongLong(CopyArray + 16)
    Select Case T
    Case 12
        For k = 0 To CountOf(Array1) - 1: CopyVariant dst + 24 * k, src + 24 * k: Next
    Case 8
        For k = 0 To CountOf(Array1) - 1
            If MemLongLong(src + 8 * k) <> 0 Then MemLongLong(dst + 8 * k) = SysAllocStringByteLen(MemLongLong(src + 8 * k), SysStringByteLen(MemLongLong(src + 8 * k)))
        Next
    Case Else
        MemCopy dst, src, CountOf(Array1) * MemLong(Array1 + 4)
        If T = 9 Or T = 13 Then
            For k = 0 To CountOf(Array1) - 1
                If MemLongLong(src + 8 * k) <> 0 Then ObjAddRef MemLongLong(src + 8 * k)
            Next
        End If
    End Select
End Function

' ---------------------------------------------------------------- classes and their objects

' Linux has no register of classes: a component is found by its file (OleOpen).
Public Function OleClassId(ByVal Class As String, ByVal Id As LongLong) As Long
    OleClassId = &H800401F3                               ' CO_E_CLASSSTRING
End Function

Public Function OleCreate(ByVal Clsid As LongLong, ByVal Out As LongLong) As Long
    OleCreate = NOT_KNOWN
End Function

Public Function OleActive(ByVal Clsid As LongLong, ByVal Out As LongLong) As Long
    OleActive = &H800401E3                                ' MK_E_UNAVAILABLE
End Function

Public Function OleCreateThere(ByVal Class As String, ByVal Server As String, ByRef Obj As LongLong) As Long
    OleCreateThere = NOT_KNOWN
End Function

Public Function OleBind(ByVal Name As String, ByRef Obj As LongLong) As Long
    If Name = "" Then OleBind = NOT_KNOWN Else OleBind = &H800401EA      ' MK_E_CANTOPENFILE
End Function

' The component File ("name.dll", as on Windows, is name.so here): beside the program, whatever the case of the letters, else where the
' system keeps its libraries. 0: there is none.
Public Function OleOpen(ByVal File As String) As LongLong
    Dim folder As String, nm As String, list As LongLong, attr As Long, k As Long, found As String, share As LongLong
    If InStr(File, "/") > 0 Then Exit Function
    Select Case LCase$(Right$(File, 4))
    Case ".dll", ".ocx": File = Left$(File, Len(File) - 4) & ".so"
    Case Else: If LCase$(Right$(File, 3)) <> ".so" Then Exit Function
    End Select
    folder = SysExePath()
    folder = Left$(folder, InStrRev(folder, "/"))
    If SysPathName(folder & File, nm, attr) Then
        found = File
    ElseIf SysListStart(folder, list) = 0 Then
        Do While SysListNext(list, nm, attr)
            If Len(nm) = Len(File) Then If LCase$(nm) = LCase$(File) Then found = nm: Exit Do
        Loop
        SysListEnd list
    End If
    If found <> "" Then found = folder & found Else found = File
    If SysLoadLibrary(found, OleOpen) <> 0 Then OleOpen = 0: Exit Function
    SysLockEnterAt VarPtr(OpenLock)
    For k = 0 To OpenCount - 1
        If Opened(k) = OleOpen Then Exit For
    Next
    If k = OpenCount Then
        ReDim Preserve Opened(0 To k)
        Opened(k) = OleOpen
        OpenCount = k + 1
    End If
    SysLockLeaveAt VarPtr(OpenLock)
    share = SysProcAddress(OleOpen, "UbeShare", 0)
    If share <> 0 Then
        list = ShareList()
        attr = ComCall(share, -1, VarPtr(list))
        ShareTheirs list
    End If
    ComAtEnd = AddressOf OleEnd
End Function

' At the end of the program (Runtime.ComAtEnd holds its address), which the C library does not get to see: the components write what waits.
Public Function OleEnd(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim k As Long, f As LongLong, hr As Long
    For k = 0 To OpenCount - 1
        f = SysProcAddress(Opened(k), "UbeLeave", 0)
        If f <> 0 Then hr = ComCall(f, -1, 1)
    Next
End Function

' (an ActiveX EXE is a program like others here)
Public Function OleServer(ByVal File As String, ByVal Class As String, ByVal Clsid As LongLong, ByRef Factory As LongLong) As Long
    OleServer = &H80040154
End Function

Public Function OleComputer() As String
    Dim b(0 To 32) As LongLong
    If gethostname(VarPtr(b(0)), 255) = 0 Then OleComputer = Utf16Of(VarPtr(b(0)))
End Function

Public Function SysLicense(ByVal Class As String, ByRef Key As String) As Boolean
End Function

' ---------------------------------------------------------------- errors

Public Function OleErrorText(ByVal Code As Long) As String
End Function

' The object is asked with a question of UBE's own (OleAnswer): the answer is an EXCEPINFO, whose memory is the asker's then.
Public Function OleErrorOf(ByVal Obj As LongLong, ByVal IidLo As LongLong, ByVal IidHi As LongLong, ByVal E As LongLong) As Boolean
    Dim g As Guid, p As LongLong
    g.Lo = Q_ERROR: g.Hi = Q_ERROR
    If ComCall(Obj, 0, VarPtr(g), VarPtr(p)) <> 0 Or p = 0 Then Exit Function
    MemCopy E, p, 64
    SysFree p
    OleErrorOf = True
End Function

Public Sub OleTellError(ByVal IidLo As LongLong, ByVal IidHi As LongLong)
    ToldSource = ErrSource()
    ToldText = ErrDescription()
    ToldFile = ErrHelpFile()
    ToldContext = ErrHelpContext()
    ToldAny = True
End Sub

Public Function OleAnswer(ByVal Question As LongLong, ByVal Out As LongLong) As Boolean
    Dim p As LongLong
    If Question <> Q_ERROR Or Not ToldAny Then Exit Function
    p = SysAlloc(64)
    If p = 0 Then Exit Function
    MemLongLong(p + 8) = NewText(StrPtr(ToldSource))
    MemLongLong(p + 16) = NewText(StrPtr(ToldText))
    If ToldFile <> "" Then MemLongLong(p + 24) = NewText(StrPtr(ToldFile))
    MemLong(p + 32) = ToldContext
    MemLongLong(Out) = p
    ToldAny = False
    OleAnswer = True
End Function

' ---------------------------------------------------------------- descriptions of interfaces: only the compiler reads them here

Public Function OleFaceInfo(ByVal Ci As LongLong) As LongLong
End Function

Public Function OleClassInfo(ByVal Clsid As LongLong, ByVal Out As LongLong) As Long
    OleClassInfo = &H80004001
End Function

Public Function OleIds(ByVal Info As LongLong, ByVal Names As LongLong, ByVal Count As Long, ByVal Ids As LongLong) As Long
    OleIds = &H80004001
End Function

Public Function OleInvoke(ByVal This As LongLong, ByVal Info As LongLong, ByVal Id As Long, ByVal Flags As Long, ByVal Params As LongLong, _
    ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    OleInvoke = &H80004001
End Function

' ---------------------------------------------------------------- a component's stay in memory: it is never unloaded

Public Sub OleReady()
End Sub

Public Sub OleForget()
End Sub

' The process ends: what a program does then too (Runtime.EndProgram).
Public Sub OleLeave(ByVal Ending As LongLong)
    If PrintAtEnd <> 0 Then ObjDefault PrintAtEnd, 0, 0
    If ClipAtEnd <> 0 Then ObjDefault ClipAtEnd, 0, 0
End Sub

' The component's function UbeShare: the caller's list of partners is at Place, which gets the one that this component uses.
Public Sub OleShare(ByVal Place As LongLong)
    MemLongLong(Place) = ShareWith(MemLongLong(Place))
End Sub

' ---------------------------------------------------------------- pictures: the system has no objects for them

Public Function OlePictureOut(ByVal P As LongLong, ByVal N As LongLong) As LongLong
End Function

Public Function OlePictureIn(ByVal Obj As LongLong, B() As Byte) As Boolean
End Function

' ---------------------------------------------------------------- the registry: there is none

Public Function OleRegisterClass(ByVal Name As String, ByVal Id As String, ByVal Lib1 As String, ByVal Wanted As Long, ByVal OneUser As Long) As Long
End Function

Public Function OleRegisterControl(ByVal Id As String, ByVal Misc As String, ByVal Image As String, ByVal OneUser As Long) As Long
End Function

Public Function OleRegisterLibrary(ByVal Id As LongLong, ByVal Wanted As Long, ByVal OneUser As Long) As Long
End Function
