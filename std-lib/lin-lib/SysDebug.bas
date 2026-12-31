Attribute VB_Name = "SysDebug"
' The socket and the shared memory between a debug build and the debugger (DebugTalk; compiler/DESIGN.md "The debugger").
Option Explicit

Private Declare Function CSocket Lib "libc.so.6" Alias "socket" (ByVal Domain As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function CConnect Lib "libc.so.6" Alias "connect" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Bytes As Long) As Long
Private Declare Function CSend Lib "libc.so.6" Alias "send" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Bytes As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function CRecv Lib "libc.so.6" Alias "recv" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Bytes As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function mmap Lib "libc.so.6" (ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Prot As Long, ByVal Flags As Long, _
    ByVal Fd As Long, ByVal Offset As LongPtr) As LongPtr
Private Declare Function getpid Lib "libc.so.6" () As Long
Private Declare Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
Private Declare Function sched_yield Lib "libc.so.6" () As Long
Private Declare Function clock_gettime Lib "libc.so.6" (ByVal Clock As Long, ByVal Ts As LongPtr) As Long
Private Declare Function ErrnoAt Lib "libc.so.6" Alias "__errno_location" () As LongPtr

#If EditBuild Then
Private Declare Function mprotect Lib "libc.so.6" (ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Prot As Long) As Long
Private Declare Function CPwrite Lib "libc.so.6" Alias "pwrite" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Bytes As LongPtr, ByVal Offset As LongPtr) As LongPtr
Private Declare Function dlopen Lib "libc.so.6" (ByVal Path As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function dlsym Lib "libc.so.6" (ByVal Handle As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function dlclose Lib "libc.so.6" (ByVal Handle As LongPtr) As Long
#End If

Private Const AF_UNIX As Long = 1
Private Const SOCK_STREAM_CLOEXEC As Long = &H80001
Private Const MSG_NOSIGNAL As Long = &H4000
Private Const O_RDWR_CLOEXEC As Long = &H80002
Private Const EINTR As Long = 4

' The socket Name, or 0 when no debugger listens there.
Public Function SysDebugOpen(ByVal Name As String) As LongLong
    Dim a(0 To 13) As LongLong, p As LongLong, n As LongLong, fd As Long
    p = Utf8Of(Name, n)
    If n > 100 Then MemFree p: Exit Function
    MemInteger(VarPtr(a(0))) = AF_UNIX
    MemCopy VarPtr(a(0)) + 2, p, n
    MemFree p
    fd = CSocket(AF_UNIX, SOCK_STREAM_CLOEXEC, 0)
    If fd < 0 Then Exit Function
    If CConnect(fd, VarPtr(a(0)), 110) <> 0 Then fd = CClose(fd): Exit Function
    SysDebugOpen = fd
End Function

Private Function Move(ByVal Pipe As LongLong, ByVal At As LongLong, ByVal Bytes As LongLong, ByVal Reading As Boolean) As Boolean
    Dim n As LongLong
    Do While Bytes > 0
        If Reading Then n = CRecv(Pipe, At, Bytes, 0) Else n = CSend(Pipe, At, Bytes, MSG_NOSIGNAL)
        If n < 0 Then
            If MemLong(ErrnoAt()) <> EINTR Then Exit Function
        ElseIf n = 0 Then
            Exit Function
        Else
            At = At + n
            Bytes = Bytes - n
        End If
    Loop
    Move = True
End Function

' A clock that all parts of the program share, finer than a statement takes that prints.
Public Function SysDebugClock() As LongLong
    Dim ts(0 To 1) As LongLong, rc As Long
    rc = clock_gettime(1, VarPtr(ts(0)))        ' CLOCK_MONOTONIC
    SysDebugClock = ts(0) * 10000000 + ts(1) \ 100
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

' The memory of the debugger: the file Name, or 0.
Public Function SysDebugMap(ByVal Name As String, ByVal Bytes As LongLong) As LongLong
    Dim p As LongLong, n As LongLong, fd As Long
    p = Utf8Of(Name, n)
    fd = COpen(p, O_RDWR_CLOEXEC, 0)
    MemFree p
    If fd < 0 Then Exit Function
    SysDebugMap = mmap(0, Bytes, 3, 1, fd, 0)        ' read and write, shared
    fd = CClose(fd)
    If SysDebugMap = -1 Then SysDebugMap = 0
End Function

Public Function SysDebugProcess() As Long
    SysDebugProcess = getpid()
End Function

' The program stops: the debugger may take the focus from it (here every program may).
Public Sub SysDebugYield()
End Sub

#If EditBuild Then
' Loads a library with changed procedures: its handle, and in Table the address of its UbePatch. 0: it cannot be loaded.
Public Function SysDebugLoad(ByVal File As String, ByRef Table As LongLong) As LongLong
    Dim h As LongLong, n(0 To 1) As LongLong, p As LongLong, size As LongLong
    p = Utf8Of(File, size)
    h = dlopen(p, 2)                                    ' RTLD_NOW
    MemFree p
    If h = 0 Then Exit Function
    n(0) = &H6863746150656255^                          ' "UbePatch"
    Table = dlsym(h, VarPtr(n(0)))
    If Table = 0 Then SysDebugUnload h Else SysDebugLoad = h
End Function

Public Sub SysDebugUnload(ByVal Handle As LongLong)
    Dim rc As Long
    rc = dlclose(Handle)
End Sub

' Bytes of the program's code are written over with the Count bytes at From. (Where /proc may not be written the pages are made writable;
' a system that forbids both keeps its code.)
Public Function SysDebugWrite(ByVal At As LongLong, ByVal From As LongLong, ByVal Count As LongLong) As Boolean
    Dim fd As Long, n(0 To 1) As LongLong, name As String, p As LongLong, size As LongLong
    name = "/proc/self/mem"
    p = Utf8Of(name, size)
    fd = COpen(p, O_RDWR_CLOEXEC, 0)
    MemFree p
    If fd >= 0 Then
        SysDebugWrite = (CPwrite(fd, From, Count, At) = Count)
        fd = CClose(fd)
        If SysDebugWrite Then Exit Function
    End If
    p = At And Not 4095^
    size = At + Count - p
    If mprotect(p, size, 7) <> 0 Then Exit Function
    If Count = 8 Then
        MemLongLong(At) = MemLongLong(From)
    ElseIf Count = 2 Then
        MemInteger(At) = MemInteger(From)
    Else
        MemCopy At, From, Count
    End If
    fd = mprotect(p, size, 5)
    SysDebugWrite = True
End Function
#End If

' A short wait of a thread while another one is stopped; 0: only the others get their turn.
Public Sub SysDebugWait(ByVal Milliseconds As Long)
    Dim rc As Long
    If Milliseconds = 0 Then rc = sched_yield() Else rc = usleep(1000 * Milliseconds)
End Sub

' (what one thread asks of another one's windows needs nothing of that one here)
Public Sub SysDebugServe()
End Sub

Public Function SysDebugServes() As Boolean
End Function
