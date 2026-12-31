Attribute VB_Name = "SysDebug"
' The pipe and the shared memory between a debug build and the debugger (DebugTalk; compiler/DESIGN.md "The debugger").
Option Explicit

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBytes As Long, _
    ByVal lpRead As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBytes As Long, _
    ByVal lpWritten As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function CreateEventW Lib "kernel32" (ByVal lpAttributes As LongPtr, ByVal bManualReset As Long, ByVal bInitialState As Long, _
    ByVal lpName As LongPtr) As LongPtr
Private Declare Function GetOverlappedResult Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpOverlapped As LongPtr, ByVal lpMoved As LongPtr, _
    ByVal bWait As Long) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function OpenFileMappingW Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hMap As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwHigh As Long, ByVal dwLow As Long, _
    ByVal nBytes As LongPtr) As LongPtr
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function WaitNamedPipeW Lib "kernel32" (ByVal lpName As LongPtr, ByVal nTimeOut As Long) As Long
Private Declare Function AllowSetForegroundWindow Lib "user32" (ByVal dwProcessId As Long) As Long
Private Declare Function PeekMessageW Lib "user32" (ByVal lpMsg As LongPtr, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, _
    ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Function InSendMessage Lib "user32" () As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByVal lpCount As LongPtr) As Long

#If EditBuild Then
Private Declare Function LoadLibraryW Lib "kernel32" (ByVal lpFileName As LongPtr) As LongPtr
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hModule As LongPtr) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpName As LongPtr) As LongPtr
Private Declare Function VirtualProtect Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal nBytes As LongPtr, ByVal flNew As Long, ByVal lpOld As LongPtr) As Long
Private Declare Function FlushInstructionCache Lib "kernel32" (ByVal hProcess As LongPtr, ByVal lpAddress As LongPtr, ByVal nBytes As LongPtr) As Long
#End If

Private Const READ_AND_WRITE As Long = &HC0000000
Private Const FILE_FLAG_OVERLAPPED As Long = &H40000000
Private Const ERROR_IO_PENDING As Long = 997
Private Const FILE_MAP_WRITE As Long = 2

' The pipe Name, or 0 when no debugger listens there.
Public Function SysDebugOpen(ByVal Name As String) As LongLong
    Dim h As LongLong, k As Long
    For k = 1 To 100
        h = CreateFileW(StrPtr(Name), READ_AND_WRITE, 0, 0, 3, FILE_FLAG_OVERLAPPED, 0)
        If h <> -1 Then SysDebugOpen = h: Exit Function
        If WaitNamedPipeW(StrPtr(Name), 100) = 0 Then Sleep 20
    Next
End Function

' (Overlapped: what a thread prints must not wait until the debugger says something to the one that is stopped, and reads)
Private Function Move(ByVal Pipe As LongLong, ByVal At As LongLong, ByVal Bytes As LongLong, ByVal Reading As Boolean) As Boolean
    Dim n As Long, ok As Long, o(0 To 3) As LongLong
    o(3) = CreateEventW(0, 1, 0, 0)                     ' OVERLAPPED.hEvent
    If o(3) = 0 Then Exit Function
    Do While Bytes > 0
        If Reading Then ok = ReadFile(Pipe, At, Bytes, 0, VarPtr(o(0))) Else ok = WriteFile(Pipe, At, Bytes, 0, VarPtr(o(0)))
        If ok = 0 Then If GetLastError() <> ERROR_IO_PENDING Then Exit Do
        n = 0
        If GetOverlappedResult(Pipe, VarPtr(o(0)), VarPtr(n), 1) = 0 Or n = 0 Then Exit Do
        At = At + n
        Bytes = Bytes - n
    Loop
    ok = CloseHandle(o(3))
    Move = (Bytes = 0)
End Function

' A clock that all parts of the program share, finer than a statement takes that prints.
Public Function SysDebugClock() As LongLong
    If QueryPerformanceCounter(VarPtr(SysDebugClock)) = 0 Then SysDebugClock = 0
End Function

Public Function SysDebugSend(ByVal Pipe As LongLong, ByVal Text As String) As Boolean
    Dim n As Long
    n = StrLenB(StrPtr(Text))
    If Not Move(Pipe, VarPtr(n), 4, False) Then Exit Function
    SysDebugSend = Move(Pipe, StrPtr(Text), n, False)
End Function

Public Function SysDebugReceive(ByVal Pipe As LongLong, ByRef Text As String) As Boolean
    Dim n As Long, s As LongLong
    If Not Move(Pipe, VarPtr(n), 4, True) Then Exit Function
    s = StrAlloc(n)
    SysDebugReceive = Move(Pipe, s, n, True)
    Text = StrTake(s)
End Function

' The memory Name of the debugger, or 0.
Public Function SysDebugMap(ByVal Name As String, ByVal Bytes As LongLong) As LongLong
    Dim h As LongLong
    h = OpenFileMappingW(FILE_MAP_WRITE, 0, StrPtr(Name))
    If h = 0 Then Exit Function
    SysDebugMap = MapViewOfFile(h, FILE_MAP_WRITE, 0, 0, Bytes)
    CloseHandle h
End Function

Public Function SysDebugProcess() As Long
    SysDebugProcess = GetCurrentProcessId()
End Function

' The program stops: the debugger may take the focus from it.
Public Sub SysDebugYield()
    Dim rc As Long
    rc = AllowSetForegroundWindow(-1)                   ' ASFW_ANY
End Sub

#If EditBuild Then
' Loads a library with changed procedures: its handle, and in Table the address of its UbePatch. 0: it cannot be loaded.
Public Function SysDebugLoad(ByVal File As String, ByRef Table As LongLong) As LongLong
    Dim h As LongLong, n(0 To 1) As LongLong
    h = LoadLibraryW(StrPtr(File))
    If h = 0 Then Exit Function
    n(0) = &H6863746150656255^                          ' "UbePatch"
    Table = GetProcAddress(h, VarPtr(n(0)))
    If Table = 0 Then SysDebugUnload h Else SysDebugLoad = h
End Function

Public Sub SysDebugUnload(ByVal Handle As LongLong)
    Dim rc As Long
    rc = FreeLibrary(Handle)
End Sub

' Bytes of the program's code are written over with the Count bytes at From.
Public Function SysDebugWrite(ByVal At As LongLong, ByVal From As LongLong, ByVal Count As LongLong) As Boolean
    Dim was As Long, rc As Long
    If VirtualProtect(At, Count, &H40, VarPtr(was)) = 0 Then Exit Function       ' PAGE_EXECUTE_READWRITE
    If Count = 8 Then
        MemLongLong(At) = MemLongLong(From)
    ElseIf Count = 2 Then
        MemInteger(At) = MemInteger(From)
    Else
        MemCopy At, From, Count
    End If
    rc = VirtualProtect(At, Count, was, VarPtr(was))
    rc = FlushInstructionCache(-1, At, Count)
    SysDebugWrite = True
End Function
#End If

' A short wait of a thread while another one is stopped; 0: only the others get their turn.
Public Sub SysDebugWait(ByVal Milliseconds As Long)
    Sleep Milliseconds
End Sub

' Does what other threads have sent to windows of this one and wait for; what is only posted stays.
Public Sub SysDebugServe()
    Dim msg(0 To 5) As LongLong, rc As Long
    rc = PeekMessageW(VarPtr(msg(0)), 0, 0, 0, &H400000)            ' PM_QS_SENDMESSAGE, PM_NOREMOVE
End Sub

' Does this thread do that now?
Public Function SysDebugServes() As Boolean
    SysDebugServes = (InSendMessage() <> 0)
End Function
