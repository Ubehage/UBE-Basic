Attribute VB_Name = "SysWin"
' The Windows side of std-lib: memory, console output, threads, locks and the end of the process.
' Only std-lib sees these names (Internal= in WinLib.ube). lin-lib has a module with the same procedures.
Option Explicit

Private Declare Function HeapCreate Lib "kernel32" (ByVal flOptions As Long, ByVal dwInitialSize As LongPtr, ByVal dwMaximumSize As LongPtr) As LongPtr
Private Declare Function HeapDestroy Lib "kernel32" (ByVal hHeap As LongPtr) As Long
Private Declare Function GetProcessHeap Lib "kernel32" () As LongPtr
Private Declare Function HeapAlloc Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare Function HeapFree Lib "kernel32" (ByVal hHeap As LongPtr, ByVal dwFlags As Long, ByVal lpMem As LongPtr) As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function GetFileType Lib "kernel32" (ByVal hFile As LongPtr) As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, ByVal lpMode As LongPtr) As Long
Private Declare Function WriteConsoleW Lib "kernel32" (ByVal hConsoleOutput As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfCharsToWrite As Long, ByVal lpNumberOfCharsWritten As LongPtr, ByVal lpReserved As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfBytesToWrite As Long, ByVal lpNumberOfBytesWritten As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, _
    ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Sub OutputDebugStringW Lib "kernel32" (ByVal lpOutputString As LongPtr)
Private Declare Function IsDebuggerPresent Lib "kernel32" () As Long
Private Declare Sub DebugBreak Lib "kernel32" ()
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function CreateThread Lib "kernel32" (ByVal lpThreadAttributes As LongPtr, ByVal dwStackSize As LongPtr, _
    ByVal lpStartAddress As LongPtr, ByVal lpParameter As LongPtr, ByVal dwCreationFlags As Long, _
    ByVal lpThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function TryAcquireSRWLockExclusive Lib "kernel32" (ByVal SRWLock As LongPtr) As Long
Private Declare Sub AcquireSRWLockExclusive Lib "kernel32" (ByVal SRWLock As LongPtr)
Private Declare Sub ReleaseSRWLockExclusive Lib "kernel32" (ByVal SRWLock As LongPtr)
Private Declare Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As LongPtr) As LongPtr
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function GetCommandLineW Lib "kernel32" () As LongPtr
Private Declare Function GetEnvironmentStringsW Lib "kernel32" () As LongPtr
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Sub GetLocalTime Lib "kernel32" (ByVal lpSystemTime As LongPtr)
Private Declare Function SetLocalTime Lib "kernel32" (ByVal lpSystemTime As LongPtr) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal ProcessHandle As LongPtr, ByVal DesiredAccess As Long, _
    ByVal TokenHandle As LongPtr) As Long
Private Declare Function LookupPrivilegeValueW Lib "advapi32" (ByVal lpSystemName As LongPtr, ByVal lpName As LongPtr, _
    ByVal lpLuid As LongPtr) As Long
Private Declare Function AdjustTokenPrivileges Lib "advapi32" (ByVal TokenHandle As LongPtr, ByVal DisableAllPrivileges As Long, _
    ByVal NewState As LongPtr, ByVal BufferLength As Long, ByVal PreviousState As LongPtr, ByVal ReturnLength As LongPtr) As Long
Private Declare Function GetLocaleInfoEx Lib "kernel32" (ByVal lpLocaleName As LongPtr, ByVal LCType As Long, _
    ByVal lpLCData As LongPtr, ByVal cchData As Long) As Long
Private Declare Function GetCalendarInfoEx Lib "kernel32" (ByVal lpLocaleName As LongPtr, ByVal Calendar As Long, _
    ByVal lpReserved As LongPtr, ByVal CalType As Long, ByVal lpCalData As LongPtr, ByVal cchData As Long, ByVal lpValue As LongPtr) As Long
Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
Private Declare Function GetNLSVersionEx Lib "kernel32" (ByVal functionId As Long, ByVal lpLocaleName As LongPtr, _
    ByVal lpVersionInformation As LongPtr) As Long
Private Declare Function LCMapStringEx Lib "kernel32" (ByVal lpLocaleName As LongPtr, ByVal dwMapFlags As Long, ByVal lpSrcStr As LongPtr, _
    ByVal cchSrc As Long, ByVal lpDestStr As LongPtr, ByVal cchDest As Long, ByVal lpVersionInformation As LongPtr, _
    ByVal lpReserved As LongPtr, ByVal sortHandle As LongPtr) As Long
Private Declare Function NlsGetCacheUpdateCount Lib "kernel32" () As Long
Private Declare Function GetTickCount64 Lib "kernel32" () As LongLong
Private Declare Function FlsAlloc Lib "kernel32" (ByVal lpCallback As LongPtr) As Long
Private Declare Function FlsFree Lib "kernel32" (ByVal dwFlsIndex As Long) As Long
Private Declare Function FlsSetValue Lib "kernel32" (ByVal dwFlsIndex As Long, ByVal lpFlsData As LongPtr) As Long
Private Declare Function FlsGetValue Lib "kernel32" (ByVal dwFlsIndex As Long) As LongPtr
Private Declare Function WaitOnAddress Lib "api-ms-win-core-synch-l1-2-0" (ByVal Address As LongPtr, _
    ByVal CompareAddress As LongPtr, ByVal AddressSize As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Sub WakeByAddressAll Lib "api-ms-win-core-synch-l1-2-0" (ByVal Address As LongPtr)
Private Declare Sub WakeByAddressSingle Lib "api-ms-win-core-synch-l1-2-0" (ByVal Address As LongPtr)
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, _
    ByVal lpCaption As LongPtr, ByVal uType As Long) As Long

Private Declare Sub GetCurrentThreadStackLimits Lib "kernel32" (ByVal LowLimit As LongPtr, ByVal HighLimit As LongPtr)
Private Declare Function SetThreadStackGuarantee Lib "kernel32" (ByVal StackSizeInBytes As LongPtr) As Long
Private Declare Function SetUnhandledExceptionFilter Lib "kernel32" (ByVal lpTopLevelExceptionFilter As LongPtr) As LongPtr
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal uExitCode As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Const HEAP_ZERO_MEMORY As Long = 8
Private Const STD_OUTPUT_HANDLE As Long = -11
Private Const STD_ERROR_HANDLE As Long = -12
Private Const CP_UTF8 As Long = 65001
Private Const THREAD_STACK As LongLong = 16777216
Private Const STACK_SIZE_PARAM_IS_A_RESERVATION As Long = &H10000
#If GtkControls Then
Private Const ERROR_BOX As Long = &H10030       ' MB_ICONEXCLAMATION, and MB_SETFOREGROUND: the active window is one of GTK's thread, and a box of this one would come up behind it
#Else
Private Const ERROR_BOX As Long = &H30          ' MB_ICONEXCLAMATION
#End If

Private mHeap As LongLong     ' where memory comes from, 0 before the first of it
Private TlsIndex As Long     ' the thread's slot, set by SysTlsStart (read only afterwards)
Private EnvBlock As LongLong ' the environment at the start (SysStart; read only afterwards)

Private Function HeapNow() As LongLong
    If mHeap = 0 Then mHeap = GetProcessHeap()
    HeapNow = mHeap
End Function

' A component has a heap of its own, which goes as a whole when it leaves memory: SysHeapGone is the last that runs of it.
Public Sub SysOwnHeap()
    mHeap = HeapCreate(0, 0, 0)
End Sub

Public Sub SysHeapGone()
    If mHeap <> 0 Then HeapDestroy mHeap
End Sub

' Memory filled with zeros; 0 when there is none.
Public Function SysAlloc(ByVal Bytes As LongLong) As LongLong
    If Bytes <= SMALL_MOST Then
        SysAlloc = SmallNew(Bytes)
        If SysAlloc <> 0 Then MemZero SysAlloc, (Bytes + 15) And Not 15^: Exit Function
    End If
    SysAlloc = HeapAlloc(HeapNow(), HEAP_ZERO_MEMORY, Bytes)
End Function

' The same, not filled in.
Public Function SysAllocRaw(ByVal Bytes As LongLong) As LongLong
    If Bytes <= SMALL_MOST Then SysAllocRaw = SmallNew(Bytes)
    If SysAllocRaw = 0 Then SysAllocRaw = HeapAlloc(HeapNow(), 0, Bytes)
End Function

Public Sub SysFree(ByVal Address As LongLong)
    If Address = 0 Then Exit Sub
    If Not SmallFree(Address) Then HeapFree HeapNow(), 0, Address
End Sub

' The block a thread keeps its own things in (Runtime.ThreadBlockNew). It is made before the thread has one and freed as its last act.
Public Function SysBlockNew(ByVal Bytes As LongLong) As LongLong
    SysBlockNew = HeapAlloc(HeapNow(), HEAP_ZERO_MEMORY, SMALL_LISTS + Bytes)
    If SysBlockNew <> 0 Then SysBlockNew = SysBlockNew + SMALL_LISTS
End Function

Public Sub SysBlockFree(ByVal Block As LongLong)
    SmallLeave
    HeapFree HeapNow(), 0, Block - SMALL_LISTS
End Sub

Public Sub SysWriteOut(ByVal Text As String)
    WriteTo STD_OUTPUT_HANDLE, Text
End Sub

Public Sub SysWriteErr(ByVal Text As String)
    WriteTo STD_ERROR_HANDLE, Text
End Sub

' To a console as UTF-16 (every character shows); to a pipe or file as UTF-8. One call per text, so
' lines from several threads do not mix.
Private Sub WriteTo(ByVal Which As Long, ByVal Text As String)
    Dim h As LongLong, units As Long, mode As Long, written As Long, bytes As Long, buf As LongLong
    h = GetStdHandle(Which)
    If h = 0 Or h = -1 Then Exit Sub
    units = StrLenB(StrPtr(Text)) \ 2
    If units = 0 Then Exit Sub
    If GetConsoleMode(h, VarPtr(mode)) <> 0 Then
        WriteConsoleW h, StrPtr(Text), units, VarPtr(written), 0
    Else
        bytes = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Text), units, 0, 0, 0, 0)
        If bytes <= 0 Then Exit Sub
        buf = MemAlloc(bytes)
        WideCharToMultiByte CP_UTF8, 0, StrPtr(Text), units, buf, bytes, 0, 0
        WriteFile h, buf, bytes, VarPtr(written), 0
        MemFree buf
    End If
End Sub

' Text as UTF-8 in new memory (MemFree it), with a zero byte after its Bytes bytes. A surrogate without its partner becomes U+FFFD.
Public Function Utf8Of(ByVal Text As String, ByRef Bytes As LongLong) As LongLong
    Dim units As Long
    units = StrLenB(StrPtr(Text)) \ 2
    Bytes = 0
    If units > 0 Then Bytes = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Text), units, 0, 0, 0, 0)
    Utf8Of = MemAlloc(Bytes + 1)
    If units > 0 Then WideCharToMultiByte CP_UTF8, 0, StrPtr(Text), units, Utf8Of, Bytes, 0, 0
End Function

' The console's line end: CR LF on Windows (vb6-lang/25-console.md).
Public Function SysLineEnd() As String
    SysLineEnd = vbCrLf
End Function

Public Function SysHasStdErr() As Boolean
    Dim h As LongLong
    h = GetStdHandle(STD_ERROR_HANDLE)
    If h = 0 Or h = -1 Then Exit Function
    ' (a program started from the desktop may find the number of a screen there)
    SysHasStdErr = (GetFileType(h) <> 0)
End Function

' Debug.Print of a debug build: to the debugger, or to a program that shows what is written there.
Public Sub SysDebugText(ByVal Text As String)
    If StrLenB(StrPtr(Text)) > 0 Then OutputDebugStringW StrPtr(Text)
End Sub

' Stops in the debugger that watches this program. False: none does.
Public Function SysDebugBreak() As Boolean
    If IsDebuggerPresent() = 0 Then Exit Function
    DebugBreak
    SysDebugBreak = True
End Function

' An error that ends the program: to standard error, or in a box when a windowed program has none.
Public Sub SysShowError(ByVal LineText As String, ByVal BoxText As String)
    If ProjectConsole <> 0 Or SysHasStdErr() Then
        SysWriteErr LineText & vbCrLf
    Else
        MessageBoxW 0, StrPtr(BoxText), StrPtr(AppTitle()), ERROR_BOX
    End If
End Sub

Public Sub SysExit(ByVal Code As Long)
    ExitProcess Code
End Sub

' ---- the stack and faults (Runtime "out of stack space", "a fault")

' The lowest and the highest address of the thread's stack.
Public Sub SysStack(ByRef Last As LongLong, ByRef Top As LongLong)
    GetCurrentThreadStackLimits VarPtr(Last), VarPtr(Top)
End Sub

' A thread of the program: some of its stack is kept for OnFault, for when all of it is used.
Public Sub SysThreadReady()
    Dim n As Long
    n = 32768
    SetThreadStackGuarantee VarPtr(n)
End Sub

Public Sub SysThreadLeave()
End Sub

Public Sub SysFaultStart()
    SetUnhandledExceptionFilter AddressOf OnFault
End Sub

' Windows found nobody who handles an exception. Pointers: EXCEPTION_POINTERS, the EXCEPTION_RECORD and the CONTEXT, which says where
' the thread goes on.
Public Function OnFault(ByVal Pointers As LongLong) As Long
    Dim r As LongLong, cx As LongLong, access As LongLong
    If Not FaultFirst() Then Exit Function
    r = MemLongLong(Pointers)
    cx = MemLongLong(Pointers + 8)
    access = -1
    If MemLong(r) = &HC0000005 And MemLong(r + 24) >= 2 Then access = MemLongLong(r + 40)
    MemLongLong(cx + 152) = FaultNote(MemLongLong(r + 16), access, MemLongLong(cx + 152), MemLong(r) = &HC00000FD)      ' Rsp
    MemLongLong(cx + 248) = AddressOf FaultOver                ' Rip
    OnFault = -1                                               ' EXCEPTION_CONTINUE_EXECUTION
End Function

Public Sub FaultOver()
    FaultEnd
End Sub

' Bytes: the text and its Length, Units: the same as a String.
Public Sub SysShowFault(ByVal Bytes As LongLong, ByVal Length As Long, ByVal Units As LongLong)
    Dim written As Long
    If ProjectConsole <> 0 Or SysHasStdErr() Then
        MemInteger(Bytes + Length) = 2573                      ' CR LF
        WriteFile GetStdHandle(STD_ERROR_HANDLE), Bytes, Length + 2, VarPtr(written), 0
    ElseIf ProjectUnattended = 0 Then
        MessageBoxW 0, Units, StrPtr(ProjectTitleText), ERROR_BOX
    End If
End Sub

' Ends the program at once, with exit code 1: nothing more of it runs.
Public Sub SysAbandon()
    TerminateProcess GetCurrentProcess(), 1
End Sub

Public Sub SysPause()
    Sleep -1
End Sub

' Starts a thread at Entry with Argument; returns its handle, or 0. The stack is only reserved, and
' committed as it is used.
Public Function SysThreadCreate(ByVal Entry As LongLong, ByVal Argument As LongLong) As LongLong
    SysThreadCreate = CreateThread(0, THREAD_STACK, Entry, Argument, STACK_SIZE_PARAM_IS_A_RESERVATION, 0)
End Function

Public Sub SysThreadWait(ByVal Handle As LongLong)
    WaitForSingleObject Handle, -1
End Sub

' True when the thread has ended (does not wait).
' Nobody will wait for it.
Public Sub SysThreadForget(ByVal Handle As LongLong)
    SysThreadClose Handle
End Sub

Public Function SysThreadDone(ByVal Handle As LongLong) As Boolean
    SysThreadDone = (WaitForSingleObject(Handle, 0) = 0)
End Function

Public Sub SysThreadClose(ByVal Handle As LongLong)
    CloseHandle Handle
End Sub

' The system's number of the calling thread.
Public Function SysThreadId() As Long
    SysThreadId = GetCurrentThreadId()
End Function

' The thread's block in the thread's own slot (AddressOf callbacks, which may come on any thread, find it
' there: Runtime.CallbackBlock). Destructor is called with the slot's value when a thread ends while
' the slot is not 0.
' Windows: a fiber-local slot, as only it has a destructor (a thread without fibers has one fiber).
Public Sub SysTlsStart(ByVal Destructor As LongLong)
    TlsIndex = FlsAlloc(Destructor)
    If TlsIndex = -1 Then SysExit 1
End Sub

' A component leaves memory: nothing of it may be called any more, and what it took goes back.
Public Sub SysLeave()
    FlsSetValue TlsIndex, 0
    FlsFree TlsIndex
    SmallGone
End Sub

Public Sub SysTlsSet(ByVal Block As LongLong)
    FlsSetValue TlsIndex, Block
End Sub

' Milliseconds since midnight, local time.
Public Function SysTimeOfDay() As Long
    Dim t(0 To 7) As Integer        ' SYSTEMTIME
    GetLocalTime VarPtr(t(0))
    SysTimeOfDay = ((t(4) * 60 + t(5)) * 60 + t(6)) * 1000 + t(7)
End Function

' Local time: the year, month, day, hour, minute, second and millisecond, Longs at Fields.
Public Sub SysClock(ByVal Fields As LongLong)
    Dim t(0 To 7) As Integer
    GetLocalTime VarPtr(t(0))
    MemLong(Fields) = t(0)
    MemLong(Fields + 4) = t(1)
    MemLong(Fields + 8) = t(3)
    MemLong(Fields + 12) = t(4)
    MemLong(Fields + 16) = t(5)
    MemLong(Fields + 20) = t(6)
    MemLong(Fields + 24) = t(7)
End Sub

' Sets the system's clock to that local time: 0, 70 when the user may not, or 5.
Public Function SysSetClock(ByVal Fields As LongLong) As Long
    Dim t(0 To 7) As Integer, token As LongLong, tp(0 To 3) As Long, e As Long
    If OpenProcessToken(GetCurrentProcess(), &H28, VarPtr(token)) = 0 Then SysSetClock = 70: Exit Function
    tp(0) = 1               ' TOKEN_PRIVILEGES: one, its number, SE_PRIVILEGE_ENABLED
    tp(3) = 2
    e = 1
    If LookupPrivilegeValueW(0, StrPtr("SeSystemtimePrivilege"), VarPtr(tp(1))) <> 0 Then
        ' (it succeeds also when the user does not have the privilege: the last error then is 1300)
        If AdjustTokenPrivileges(token, 0, VarPtr(tp(0)), 0, 0, 0) <> 0 Then e = GetLastError()
    End If
    CloseHandle token
    If e <> 0 Then SysSetClock = 70: Exit Function
    t(0) = MemLong(Fields)
    t(1) = MemLong(Fields + 4)
    t(3) = MemLong(Fields + 8)
    t(4) = MemLong(Fields + 12)
    t(5) = MemLong(Fields + 16)
    t(6) = MemLong(Fields + 20)
    t(7) = MemLong(Fields + 24)
    ' Twice: the first time Windows reckons with the summer or winter time of the old date (VB6 sets it once, an hour wrong then).
    If SetLocalTime(VarPtr(t(0))) = 0 Then SysSetClock = 5: Exit Function
    If SetLocalTime(VarPtr(t(0))) = 0 Then SysSetClock = 5
End Function

' ---- the user's locale (00-foundations.md "Locale")

Private Function LocaleNumber(ByVal What As Long) As Long
    If GetLocaleInfoEx(0, What Or &H20000000, VarPtr(LocaleNumber), 2) = 0 Then LocaleNumber = 0     ' LOCALE_RETURN_NUMBER
End Function

' A text of the user's locale by its number in Windows (LCTYPE), "" when there is none.
Public Function SysLocale(ByVal What As Long) As String
    Dim b(0 To 255) As Integer, n As Long
    n = GetLocaleInfoEx(0, What, VarPtr(b(0)), 256)
    If n > 1 Then
        SysLocale = StrRepeatUnit(n - 1, 32)
        MemCopy StrPtr(SysLocale), VarPtr(b(0)), (n - 1) * 2
    End If
End Function

' ---- the user's order of text (TextOrder.bas)

' The user's LCID; 4096 for a locale without one of its own.
Public Function SysTextLcid() As Long
    SysTextLcid = GetUserDefaultLCID()
End Function

' The number of the user's order, for a locale without an LCID: the one with the same version of Windows' order.
Public Function SysTextOrder() As Long
    Dim v(0 To 7) As Long, w(0 To 7) As Long, k As Long, name As String
    v(0) = 32
    If GetNLSVersionEx(1, 0, VarPtr(v(0))) = 0 Then Exit Function
    For k = 1 To TEXT_ORDERS - 1
        name = TextOrderName(k)
        w(0) = 32
        If GetNLSVersionEx(1, StrPtr(name), VarPtr(w(0))) <> 0 Then
            If w(4) = v(4) And w(5) = v(5) And w(6) = v(6) And w(7) = v(7) Then SysTextOrder = k: Exit Function
        End If
    Next
End Function

' The table of an order that TextData leaves out: none, SysTextKey makes the keys.
Public Function SysOrderData(ByVal Order As Long) As String
End Function

' The key of a text in an order without a table: Windows' own sort key without case, kana and width.
Public Function SysTextKey(ByVal S As LongLong, ByVal Order As Long) As LongLong
    Dim n As Long, name As String, bytes As LongLong
    name = TextOrderName(Order)
    bytes = StrLenB(S) \ 2
    If bytes = 0 Then SysTextKey = StrAlloc(0): Exit Function
    If bytes > 268435456 Then RaiseNumber 14
    n = LCMapStringEx(StrPtr(name), &H30401, S, CLng(bytes), 0, 0, 0, 0, 0)
    If n <= 0 Then RaiseNumber 5
    SysTextKey = StrAlloc(n)
    If LCMapStringEx(StrPtr(name), &H30401, S, CLng(bytes), SysTextKey, n, 0, 0, 0) = 0 Then RaiseNumber 5
End Function

' A number that is another one after the user changed the settings of the locale.
Public Function SysLocaleAge() As LongLong
    SysLocaleAge = NlsGetCacheUpdateCount()
End Function

' The last year of the hundred that a year of two digits is in.
Public Function SysYearMax() As Long
    If GetCalendarInfoEx(0, 1, 0, &H20000030, 0, 0, VarPtr(SysYearMax)) = 0 Then SysYearMax = 2049
End Function

' The first day of the week, 1 = Sunday (Windows counts from Monday = 0).
Public Function SysFirstDay() As Long
    SysFirstDay = (LocaleNumber(&H100C) + 1) Mod 7 + 1
End Function

' The first week of the year: 1 with 1 January, 2 the first with four days, 3 the first whole one.
Public Function SysFirstWeek() As Long
    Select Case LocaleNumber(&H100D)
    Case 1: SysFirstWeek = 3
    Case 2: SysFirstWeek = 2
    Case Else: SysFirstWeek = 1
    End Select
End Function

' The user's language is Chinese, Japanese or Korean: Date$ gives the year first.
Public Function SysYearFirst() As Boolean
    Select Case LocaleNumber(1) And 1023
    Case 4, 17, 18: SysYearFirst = True
    End Select
End Function

Public Function SysTlsGet() As LongLong
    SysTlsGet = FlsGetValue(TlsIndex)
End Function

' Waits while the Long at Address is Value: True once it is not, False when Milliseconds ran out first
' (-1: no limit). SysWakeAll wakes the waiters after the value has changed.
Public Function SysWaitWhile(ByVal Address As LongLong, ByVal Value As Long, ByVal Milliseconds As Long) As Boolean
    Dim deadline As LongLong, remain As LongLong, v As Long, ok As Long
    v = Value
    If Milliseconds >= 0 Then deadline = GetTickCount64() + Milliseconds
    Do
        If AtomicAdd(MemLong(Address), 0) <> Value Then SysWaitWhile = True: Exit Function
        If Milliseconds < 0 Then
            remain = -1
        Else
            remain = deadline - GetTickCount64()
            If remain <= 0 Then Exit Function
        End If
        ok = WaitOnAddress(Address, VarPtr(v), 4, remain)
    Loop
End Function

Public Sub SysWakeAll(ByVal Address As LongLong)
    WakeByAddressAll Address
End Sub

Public Sub SysWakeOne(ByVal Address As LongLong)
    WakeByAddressSingle Address
End Sub

' A clock that only goes forward, in milliseconds.
Public Function SysMilliseconds() As LongLong
    SysMilliseconds = GetTickCount64()
End Function

' A lock is a LongLong variable that starts as 0 (an SRW lock).
Public Sub SysLockEnter(ByRef LockVar As LongLong)
#If LockCheck Then
    LockBegins VarPtr(LockVar)
#End If
    AcquireSRWLockExclusive VarPtr(LockVar)
End Sub

' True: this thread has it now; it does not wait.
Public Function SysLockTry(ByRef LockVar As LongLong) As Boolean
    SysLockTry = (TryAcquireSRWLockExclusive(VarPtr(LockVar)) And 255) <> 0
#If LockCheck Then
    If SysLockTry Then LockBegins VarPtr(LockVar)
#End If
End Function

Public Sub SysLockLeave(ByRef LockVar As LongLong)
#If LockCheck Then
    LockOver
#End If
    ReleaseSRWLockExclusive VarPtr(LockVar)
End Sub

' The same for a lock kept in memory at Address (8 bytes that start as 0).
Public Sub SysLockEnterAt(ByVal Address As LongLong)
#If LockCheck Then
    LockBegins Address
#End If
    AcquireSRWLockExclusive Address
End Sub

Public Sub SysLockLeaveAt(ByVal Address As LongLong)
#If LockCheck Then
    LockOver
#End If
    ReleaseSRWLockExclusive Address
End Sub

' ---- the libraries of a program's Declares (00-foundations.md "Declare statements")

' Loads library Name (it stays loaded; Windows adds ".dll" itself): 0 and its handle, or VB6's error
' number: 53 file not found (LoadLibraryW reports a missing folder so too), 76 path not found, 7 out of
' memory, 48 any other failure.
Public Function SysLoadLibrary(ByVal Name As String, ByRef Handle As LongLong) As Long
    Handle = LoadLibraryW(StrPtr(Name))
    If Handle <> 0 Then Exit Function
    Select Case GetLastError()
    Case 2, 126: SysLoadLibrary = 53     ' ERROR_FILE_NOT_FOUND, ERROR_MOD_NOT_FOUND
    Case 3: SysLoadLibrary = 76          ' ERROR_PATH_NOT_FOUND
    Case 8, 14: SysLoadLibrary = 7       ' not enough memory
    Case Else: SysLoadLibrary = 48
    End Select
End Function

' The address of Name (or of the ordinal, when it is not 0) in the library Handle, or 0.
' GetProcAddress takes an ANSI name; entry names are ASCII.
Public Function SysProcAddress(ByVal Handle As LongLong, ByVal Name As String, ByVal Ordinal As LongLong) As LongLong
    Dim b As LongLong, n As LongLong, k As LongLong, u As Long
    If Ordinal <> 0 Then SysProcAddress = GetProcAddress(Handle, Ordinal): Exit Function
    n = StrLenB(StrPtr(Name)) \ 2
    b = MemAlloc(n + 1)
    For k = 0 To n - 1
        u = MemInteger(StrPtr(Name) + k * 2) And &HFFFF&
        If u > 127 Then u = 63
        MemByte(b + k) = u
    Next
    SysProcAddress = GetProcAddress(Handle, b)
    MemFree b
End Function

' GetLastError, for Err.LastDllError.
Public Function SysLastError() As Long
    SysLastError = GetLastError()
End Function

' ---- the start of the program and its command line

' At the start of the program, before any other code: keeps a copy of the environment, as Environ gives the program what it was
' started with.
Public Sub SysStart(ByVal Argc As LongLong, ByVal Argv As LongLong)
    EnvBlock = GetEnvironmentStringsW()
End Sub

' The copy: texts NAME=value one after the other, each with a zero at its end, one more after the last.
Public Function SysEnvBlock() As LongLong
    SysEnvBlock = EnvBlock
End Function

' Command$ (00-foundations.md "Command$"): GetCommandLineW without the program's name, as VB6 cuts it:
' a quoted name ends at its closing quote, otherwise at the first space; then spaces (not tabs) are
' skipped and the rest is given unchanged.
Public Function SysCommandLine() As String
    Dim p As LongLong, n As LongLong, i As LongLong
    p = GetCommandLineW()
    If p = 0 Then Exit Function
    Do While MemInteger(p + n * 2) <> 0
        n = n + 1
    Loop
    If n > 0 Then
        If MemInteger(p) = 34 Then
            i = 1
            Do While i < n
                If MemInteger(p + i * 2) = 34 Then Exit Do
                i = i + 1
            Loop
            If i < n Then i = i + 1
        Else
            Do While i < n
                If MemInteger(p + i * 2) = 32 Then Exit Do
                i = i + 1
            Loop
        End If
    End If
    Do While i < n
        If MemInteger(p + i * 2) <> 32 Then Exit Do
        i = i + 1
    Loop
    n = n - i
    p = StrAlloc(n * 2)
    If n > 0 Then MemCopy p, GetCommandLineW() + i * 2, n * 2
    SysCommandLine = StrTake(p)
End Function
