Attribute VB_Name = "DebugPort"
' What the debugger needs of the system: a named pipe (Windows) or a socket in a private folder (Linux) that the program connects to,
' memory shared with it, and starting, watching and ending the program. The other side is std-lib's SysDebug.
' A handle is 0 when there is none.
Option Explicit

#If Win32 Then

Private Declare Function CreateNamedPipeW Lib "kernel32" (ByVal lpName As LongPtr, ByVal dwOpenMode As Long, ByVal dwPipeMode As Long, ByVal nMax As Long, _
    ByVal nOut As Long, ByVal nIn As Long, ByVal nTimeOut As Long, ByVal lpSecurity As LongPtr) As LongPtr
Private Declare Function ConnectNamedPipe Lib "kernel32" (ByVal hPipe As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function SetNamedPipeHandleState Lib "kernel32" (ByVal hPipe As LongPtr, lpMode As Long, ByVal lpMax As LongPtr, ByVal lpTime As LongPtr) As Long
Private Declare Function GetNamedPipeClientProcessId Lib "kernel32" (ByVal hPipe As LongPtr, lpId As Long) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hPipe As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As Long, ByVal lpRead As LongPtr, _
    lpAvail As Long, ByVal lpLeft As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBytes As Long, lpRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBytes As Long, lpWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CreateFileMappingW Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpSecurity As LongPtr, ByVal flProtect As Long, ByVal nHigh As Long, _
    ByVal nLow As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hMap As LongPtr, ByVal dwAccess As Long, ByVal nHigh As Long, ByVal nLow As Long, ByVal nBytes As LongPtr) As LongPtr
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpAddress As LongPtr) As Long
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApp As LongPtr, ByVal lpCommand As LongPtr, ByVal lpProcSec As LongPtr, ByVal lpThreadSec As LongPtr, _
    ByVal bInherit As Long, ByVal dwFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpFolder As LongPtr, ByVal lpStartup As LongPtr, ByVal lpInfo As LongPtr) As Long
Private Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hObject As LongPtr, ByVal nTime As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, lpCode As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal nCode As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal nMilliseconds As Long)
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpTo As LongPtr, ByVal lpFrom As LongPtr, ByVal nBytes As LongPtr)

Private mCount As Long
Private Declare Function ResumeThread Lib "kernel32" (ByVal hThread As LongPtr) As Long
Private Declare Function CreateJobObjectW Lib "kernel32" (ByVal lpSecurity As LongPtr, ByVal lpName As LongPtr) As LongPtr
Private Declare Function SetInformationJobObject Lib "kernel32" (ByVal hJob As LongPtr, ByVal nClass As Long, ByVal lpInfo As LongPtr, ByVal nBytes As Long) As Long
Private Declare Function AssignProcessToJobObject Lib "kernel32" (ByVal hJob As LongPtr, ByVal hProcess As LongPtr) As Long
Private mMaps As Collection            ' the handles of the memory, by its address
Private mJob As LongPtr                ' the started programs end with this process, whatever ends it: see EndWithUs;
Private mWholeJob As LongPtr           ' and these with all that they start themselves

' A name that no other debugger uses.
Public Function PortName() As String
    mCount = mCount + 1
    PortName = "\\.\pipe\ube-debug-" & GetCurrentProcessId() & "-" & mCount & "-" & CLng(Rnd * 1000000000)
End Function

' Waits for a part of the program at the pipe Name. (Its default security lets in only the user, administrators and the system.)
Public Function PortListen(ByVal Name As String) As LongPtr
    PortListen = CreateNamedPipeW(StrPtr(Name), 3, 1 Or 8, 255, 65536, 65536, 0, 0)       ' both ways; PIPE_NOWAIT, no remote clients
    If PortListen = -1 Then PortListen = 0
End Function

' The part that has connected to Listener, which becomes the next one; 0 when none has.
Public Function PortAccept(Listener As LongPtr, ByVal Name As String) As LongPtr
    Dim mode As Long
    If Listener = 0 Then Exit Function
    If ConnectNamedPipe(Listener, 0) = 0 Then If GetLastError() <> 535 Then Exit Function      ' ERROR_PIPE_CONNECTED
    PortAccept = Listener
    SetNamedPipeHandleState PortAccept, mode, 0, 0       ' (from here on a read waits)
    Listener = PortListen(Name)
End Function

Public Function PortClient(ByVal Pipe As LongPtr) As Long
    GetNamedPipeClientProcessId Pipe, PortClient
End Function

' The bytes that can be read now, -1 when the other side has gone.
Public Function PortWaiting(ByVal Pipe As LongPtr) As Long
    If PeekNamedPipe(Pipe, 0, 0, 0, PortWaiting, 0) = 0 Then PortWaiting = -1
End Function

Private Function Move(ByVal Pipe As LongPtr, ByVal At As LongPtr, ByVal Bytes As Long, ByVal Reading As Boolean) As Boolean
    Dim n As Long, ok As Long
    Do While Bytes > 0
        If Reading Then ok = ReadFile(Pipe, At, Bytes, n, 0) Else ok = WriteFile(Pipe, At, Bytes, n, 0)
        If ok = 0 Or n = 0 Then Exit Function
        At = At + n
        Bytes = Bytes - n
    Loop
    Move = True
End Function

Public Sub PortClose(ByVal Handle As LongPtr)
    If Handle <> 0 Then CloseHandle Handle
End Sub

' New memory of Bytes zero bytes that the program finds as Name.
Public Function PortMemory(ByVal Bytes As Long, Name As String) As LongPtr
    Dim h As LongPtr
    mCount = mCount + 1
    Name = "Local\ube-debug-" & GetCurrentProcessId() & "-" & mCount & "-" & CLng(Rnd * 1000000000)
    h = CreateFileMappingW(-1, 0, 4, 0, Bytes, StrPtr(Name))
    If h <> 0 Then PortMemory = MapViewOfFile(h, 2, 0, 0, Bytes)
    If PortMemory <> 0 Then
        If mMaps Is Nothing Then Set mMaps = New Collection
        mMaps.Add h, CStr(PortMemory)
    End If
End Function

' The memory at Address is not needed any more.
Public Sub PortForget(ByVal Address As LongPtr, ByVal Bytes As Long, ByVal Name As String)
    If Address = 0 Then Exit Sub
    UnmapViewOfFile Address
    CloseHandle mMaps(CStr(Address))
    mMaps.Remove CStr(Address)
End Sub

' What the programs that are started from now on find with Environ$(Name); Value "": nothing.
Public Sub PortSetting(ByVal Name As String, ByVal Value As String)
    If Value = "" Then SetEnvironmentVariableW StrPtr(Name), 0 Else SetEnvironmentVariableW StrPtr(Name), StrPtr(Value)
End Sub

' Starts the program with UBE_DEBUG = Name: its handle, and Id. It ends when this process does; Whole: what it starts itself too.
Public Function PortStart(ByVal File As String, ByVal Arguments As String, ByVal Folder As String, ByVal Name As String, Id As Long, Optional ByVal Whole As Boolean) As LongPtr
    Dim start(0 To 12) As LongLong, info(0 To 2) As LongLong, cmd As String, ok As Long, layer As String, flags As Long
    start(0) = 104
    cmd = """" & File & """"
    If Arguments <> "" Then cmd = cmd & " " & Arguments
    SetEnvironmentVariableW StrPtr("UBE_DEBUG"), StrPtr(Name)
    flags = 4                                ' CREATE_SUSPENDED
    ok = CreateProcessW(0, StrPtr(cmd), 0, 0, 1, flags, 0, IIf(Folder = "", 0, StrPtr(Folder)), VarPtr(start(0)), VarPtr(info(0)))
    If ok = 0 And Err.LastDllError = 740 Then
        ' its manifest wants an administrator: here it has the rights of the debugger, as a program in VB6's IDE has those of the IDE
        layer = "RunAsInvoker"
        SetEnvironmentVariableW StrPtr("__COMPAT_LAYER"), StrPtr(layer)
        ok = CreateProcessW(0, StrPtr(cmd), 0, 0, 1, flags, 0, IIf(Folder = "", 0, StrPtr(Folder)), VarPtr(start(0)), VarPtr(info(0)))
        SetEnvironmentVariableW StrPtr("__COMPAT_LAYER"), 0
    End If
    If ok <> 0 Then
        If Whole Then EndWithUs info(0), mWholeJob, &H2000 Else EndWithUs info(0), mJob, &H3000        ' KILL_ON_JOB_CLOSE, SILENT_BREAKAWAY_OK
        ResumeThread info(1)
        CloseHandle info(1)
        PortStart = info(0)
        CopyMemory VarPtr(Id), VarPtr(info(2)), 4
    End If
    SetEnvironmentVariableW StrPtr("UBE_DEBUG"), 0
End Function

' A program that is debugged ends when the debugger is ended by force, as in VB6, where it runs in the IDE's own process. What it started itself does not,
' but the compiler's tools do.
Private Sub EndWithUs(ByVal Process As LongPtr, Job As LongPtr, ByVal Flags As Long)
    Dim limits(0 To 17) As LongLong          ' JOBOBJECT_EXTENDED_LIMIT_INFORMATION, LimitFlags at 16
    If Job = 0 Then
        Job = CreateJobObjectW(0, 0)
        limits(2) = Flags
        SetInformationJobObject Job, 9, VarPtr(limits(0)), 144
    End If
    AssignProcessToJobObject Job, Process
End Sub

Public Function PortEnded(ByVal Process As LongPtr, Code As Long) As Boolean
    If WaitForSingleObject(Process, 0) <> 0 Then Exit Function
    GetExitCodeProcess Process, Code
    PortEnded = True
End Function

Public Sub PortKill(ByVal Process As LongPtr)
    TerminateProcess Process, 1
End Sub

Public Sub PortSleep(ByVal Milliseconds As Long)
    Sleep Milliseconds
End Sub

' (pipes and memory are no files)
Public Sub PortDone(ByVal Name As String)
End Sub

Public Sub PortSweep()
End Sub

#Else

Private Declare Function CSocket Lib "libc.so.6" Alias "socket" (ByVal Domain As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function CBind Lib "libc.so.6" Alias "bind" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Bytes As Long) As Long
Private Declare Function CListen Lib "libc.so.6" Alias "listen" (ByVal Fd As Long, ByVal Backlog As Long) As Long
Private Declare Function CAccept Lib "libc.so.6" Alias "accept4" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Bytes As LongPtr, ByVal Flags As Long) As Long
Private Declare Function getsockopt Lib "libc.so.6" (ByVal Fd As Long, ByVal Level As Long, ByVal Name As Long, ByVal Value As LongPtr, Bytes As Long) As Long
Private Declare Function CSend Lib "libc.so.6" Alias "send" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Bytes As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function CRecv Lib "libc.so.6" Alias "recv" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Bytes As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function mkdtemp Lib "libc.so.6" (ByVal Template As LongPtr) As LongPtr
Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function ftruncate Lib "libc.so.6" (ByVal Fd As Long, ByVal Length As LongPtr) As Long
Private Declare Function mmap Lib "libc.so.6" (ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Prot As Long, ByVal Flags As Long, ByVal Fd As Long, _
    ByVal Offset As LongPtr) As LongPtr
Private Declare Function munmap Lib "libc.so.6" (ByVal Address As LongPtr, ByVal Length As LongPtr) As Long
Private Declare Function unlink Lib "libc.so.6" (ByVal Path As LongPtr) As Long
Private Declare Function unlinkat Lib "libc.so.6" (ByVal Folder As Long, ByVal Name As LongPtr, ByVal Flags As Long) As Long
Private Declare Function rmdir Lib "libc.so.6" (ByVal Path As LongPtr) As Long
Private Declare Function getpid Lib "libc.so.6" () As Long
Private Declare Function fork Lib "libc.so.6" () As Long
Private Declare Function prctl Lib "libc.so.6" (ByVal Option1 As Long, ByVal Value As LongPtr) As Long
Private Declare Function execv Lib "libc.so.6" (ByVal Path As LongPtr, ByVal Arguments As LongPtr) As Long
Private Declare Function chdir Lib "libc.so.6" (ByVal Path As LongPtr) As Long
Private Declare Function setenv Lib "libc.so.6" (ByVal Name As LongPtr, ByVal Value As LongPtr, ByVal Overwrite As Long) As Long
Private Declare Sub CExit Lib "libc.so.6" Alias "_exit" (ByVal Code As Long)
Private Declare Function waitpid Lib "libc.so.6" (ByVal Pid As Long, Status As Long, ByVal Options As Long) As Long
Private Declare Function CKill Lib "libc.so.6" Alias "kill" (ByVal Pid As Long, ByVal Signal As Long) As Long
Private Declare Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (ByVal pTo As LongPtr, ByVal pFrom As LongPtr, ByVal nBytes As LongPtr)

Private mFolder As String              ' /tmp/ube-debug-, the number of this process, "-" and six letters; there while it has a file in it
Private mCount As Long

' A text for the C library: UTF-8 with a closing zero.
Private Function CText(ByVal Text As String) As Byte()
    Dim b() As Byte, k As Long, n As Long, u As Long
    ReDim b(0 To 3 * Len(Text) + 1)
    For k = 1 To Len(Text)
        u = AscW(Mid$(Text, k, 1)) And &HFFFF&
        If u >= &HD800& And u < &HDC00& And k < Len(Text) Then
            k = k + 1
            u = &H10000 + (u - &HD800&) * 1024 + (AscW(Mid$(Text, k, 1)) And &H3FF)
            b(n) = &HF0 Or (u \ 262144): b(n + 1) = &H80 Or ((u \ 4096) And 63): b(n + 2) = &H80 Or ((u \ 64) And 63): b(n + 3) = &H80 Or (u And 63)
            n = n + 4
        ElseIf u < 128 Then
            b(n) = u: n = n + 1
        ElseIf u < 2048 Then
            b(n) = &HC0 Or (u \ 64): b(n + 1) = &H80 Or (u And 63): n = n + 2
        Else
            b(n) = &HE0 Or (u \ 4096): b(n + 1) = &H80 Or ((u \ 64) And 63): b(n + 2) = &H80 Or (u And 63): n = n + 3
        End If
    Next
    CText = b
End Function

' A name that no other debugger uses: a socket in a new folder that only the user can open.
Public Function PortName() As String
    Dim b() As Byte, k As Long
    If mFolder = "" Then
        ' (whoever uses the engine: a debugger without windows that was ended by force left its folder too)
        PortSweep
        b = CText("/tmp/ube-debug-" & getpid() & "-XXXXXX")
        If mkdtemp(VarPtr(b(0))) = 0 Then Exit Function
        Do While b(k) <> 0
            mFolder = mFolder & Chr$(b(k))
            k = k + 1
        Loop
    End If
    mCount = mCount + 1
    PortName = mFolder & "/talk" & mCount
End Function

Public Function PortListen(ByVal Name As String) As LongPtr
    Dim a(0 To 13) As LongLong, b() As Byte, fd As Long, family As Integer
    fd = CSocket(1, &H80801, 0)              ' a stream; SOCK_NONBLOCK and SOCK_CLOEXEC
    If fd < 0 Then Exit Function
    b = CText(Name)
    family = 1
    CopyMemory VarPtr(a(0)), VarPtr(family), 2
    CopyMemory VarPtr(a(0)) + 2, VarPtr(b(0)), Len(Name)
    If CBind(fd, VarPtr(a(0)), 110) <> 0 Then fd = CClose(fd): Exit Function
    If CListen(fd, 16) <> 0 Then fd = CClose(fd): Exit Function
    PortListen = fd
End Function

Public Function PortAccept(Listener As LongPtr, ByVal Name As String) As LongPtr
    Dim fd As Long
    If Listener = 0 Then Exit Function
    fd = CAccept(Listener, 0, 0, &H80000)
    If fd > 0 Then PortAccept = fd
End Function

Public Function PortClient(ByVal Pipe As LongPtr) As Long
    Dim c(0 To 2) As Long, n As Long
    n = 12
    If getsockopt(Pipe, 1, 17, VarPtr(c(0)), n) = 0 Then PortClient = c(0)          ' SO_PEERCRED
End Function

Public Function PortWaiting(ByVal Pipe As LongPtr) As Long
    Dim b(0 To 7) As Byte, n As LongPtr
    n = CRecv(Pipe, VarPtr(b(0)), 4, 2 Or 64)            ' MSG_PEEK, MSG_DONTWAIT
    If n = 0 Then PortWaiting = -1 Else If n > 0 Then PortWaiting = n
End Function

Private Function Move(ByVal Pipe As LongPtr, ByVal At As LongPtr, ByVal Bytes As Long, ByVal Reading As Boolean) As Boolean
    Dim n As LongPtr
    Do While Bytes > 0
        If Reading Then n = CRecv(Pipe, At, Bytes, 0) Else n = CSend(Pipe, At, Bytes, &H4000)
        If n <= 0 Then Exit Function
        At = At + n
        Bytes = Bytes - n
    Loop
    Move = True
End Function

Public Sub PortClose(ByVal Handle As LongPtr)
    Dim rc As Long
    If Handle <> 0 Then rc = CClose(Handle)
End Sub

Public Function PortMemory(ByVal Bytes As Long, Name As String) As LongPtr
    Dim b() As Byte, fd As Long, rc As Long
    mCount = mCount + 1
    Name = mFolder & "/map" & mCount
    b = CText(Name)
    fd = COpen(VarPtr(b(0)), &H800C2, 384)               ' read and write, new, O_CLOEXEC, for the user only
    If fd < 0 Then Exit Function
    If ftruncate(fd, Bytes) = 0 Then PortMemory = mmap(0, Bytes, 3, 1, fd, 0)
    If PortMemory = -1 Then PortMemory = 0
    rc = CClose(fd)
End Function

Public Sub PortForget(ByVal Address As LongPtr, ByVal Bytes As Long, ByVal Name As String)
    Dim b() As Byte, rc As Long
    If Address <> 0 Then rc = munmap(Address, Bytes)
    PortDone Name
End Sub

' Nobody needs the name from PortName any more: its file goes, and the folder with the last one.
Public Sub PortDone(ByVal Name As String)
    Dim b() As Byte, rc As Long
    If Name = "" Then Exit Sub
    b = CText(Name)
    rc = unlink(VarPtr(b(0)))
    If mFolder = "" Then Exit Sub
    b = CText(mFolder)
    If rmdir(VarPtr(b(0))) = 0 Then mFolder = ""
End Sub

' Removes the folders of debuggers that were ended by force. Everybody can write in /tmp: only files with our names go, and never through a link.
Public Sub PortSweep()
    Dim f As String, list As Collection, k As Long, fd As Long, b() As Byte, w() As String, rc As Long
    Set list = New Collection
    f = Dir$("/tmp/ube-debug-*", vbDirectory)
    Do While f <> ""
        w = Split(f, "-")
        If UBound(w) = 3 Then If w(2) <> "" And Not w(2) Like "*[!0-9]*" And Len(w(2)) < 10 Then If CKill(CLng(w(2)), 0) <> 0 Then list.Add f
        f = Dir$()
    Loop
    For k = 1 To list.Count
        b = CText("/tmp/" & list(k))
        fd = COpen(VarPtr(b(0)), &HB0000, 0)                 ' O_DIRECTORY, O_NOFOLLOW, O_CLOEXEC
        If fd >= 0 Then
            f = Dir$("/tmp/" & list(k) & "/*")
            Do While f <> ""
                If f Like "talk#*" Or f Like "map#*" Then b = CText(f): rc = unlinkat(fd, VarPtr(b(0)), 0)
                f = Dir$()
            Loop
            rc = CClose(fd)
            b = CText("/tmp/" & list(k))
            rc = rmdir(VarPtr(b(0)))
        End If
    Next
End Sub

' The words of a command line, as a program's Command$ is split: "..." holds spaces.
Private Function Words(ByVal Line As String) As Collection
    Dim k As Long, w As String, c As String, isIn As Boolean, has As Boolean
    Set Words = New Collection
    For k = 1 To Len(Line)
        c = Mid$(Line, k, 1)
        If c = """" Then
            isIn = Not isIn
            has = True
        ElseIf c = " " And Not isIn Then
            If has Then Words.Add w
            w = "": has = False
        Else
            w = w & c: has = True
        End If
    Next
    If has Then Words.Add w
End Function

Public Sub PortSetting(ByVal Name As String, ByVal Value As String)
    Dim n() As Byte, v() As Byte, k As Long
    n = CText(Name): v = CText(Value)
    k = setenv(VarPtr(n(0)), VarPtr(v(0)), 1)
End Sub

Public Function PortStart(ByVal File As String, ByVal Arguments As String, ByVal Folder As String, ByVal Name As String, Id As Long, Optional ByVal Whole As Boolean) As LongPtr
    Dim list As Collection, all() As Byte, one() As Byte, at() As LongLong, k As Long, j As Long, n As Long
    Dim path() As Byte, where() As Byte, var() As Byte, value() As Byte
    ' (everything is ready before fork: the child may only call the system)
    Set list = Words(Arguments)
    ReDim at(0 To list.Count + 1)
    ReDim all(0 To 3 * Len(Arguments) + 3 * Len(File) + 64)
    path = CText(File): where = CText(Folder): var = CText("UBE_DEBUG"): value = CText(Name)
    For k = 0 To list.Count
        If k = 0 Then one = CText(File) Else one = CText(list(k))
        at(k) = VarPtr(all(n))
        j = 0
        Do While one(j) <> 0
            all(n) = one(j): n = n + 1: j = j + 1
        Loop
        n = n + 1
    Next
    Id = fork()
    If Id = 0 Then
        k = prctl(1, 9)                        ' PR_SET_PDEATHSIG: it ends when this process is ended by force, as in VB6
        If Folder <> "" Then k = chdir(VarPtr(where(0)))
        k = setenv(VarPtr(var(0)), VarPtr(value(0)), 1)
        k = execv(VarPtr(path(0)), VarPtr(at(0)))
        CExit 127
    End If
    If Id > 0 Then PortStart = Id
End Function

Public Function PortEnded(ByVal Process As LongPtr, Code As Long) As Boolean
    Dim status As Long
    If waitpid(Process, status, 1) <> Process Then Exit Function          ' WNOHANG
    If (status And 127) = 0 Then Code = (status \ 256) And 255 Else Code = 128 + (status And 127)
    PortEnded = True
End Function

Public Sub PortKill(ByVal Process As LongPtr)
    Dim rc As Long
    rc = CKill(Process, 9)
End Sub

Public Sub PortSleep(ByVal Milliseconds As Long)
    Dim rc As Long
    rc = usleep(Milliseconds * 1000)
End Sub


#End If

' ---------------------------------------------------------------- the same on every system

' The 32-bit number at Address.
Public Function PortNumber(ByVal Address As LongPtr) As Long
    CopyMemory VarPtr(PortNumber), Address, 4
End Function


' A message: its length in 4 bytes, then the text in UTF-16.
Public Function PortSend(ByVal Pipe As LongPtr, ByVal Text As String) As Boolean
    Dim n As Long
    n = LenB(Text)
    If Not Move(Pipe, VarPtr(n), 4, False) Then Exit Function
    PortSend = Move(Pipe, StrPtr(Text), n, False)
End Function

Public Function PortReceive(ByVal Pipe As LongPtr, Text As String) As Boolean
    Dim n As Long
    If Not Move(Pipe, VarPtr(n), 4, True) Then Exit Function
    If n < 0 Or n > 100000000 Then Exit Function
    Text = String$(n \ 2, " ")
    PortReceive = Move(Pipe, StrPtr(Text), n, True)
End Function

Public Function PortByte(ByVal Address As LongPtr) As Long
    Dim b As Byte
    CopyMemory VarPtr(b), Address, 1
    PortByte = b
End Function

Public Sub PortSetByte(ByVal Address As LongPtr, ByVal Value As Long)
    Dim b As Byte
    b = Value
    CopyMemory Address, VarPtr(b), 1
End Sub

Public Sub PortSetLong(ByVal Address As LongPtr, ByVal Value As Long)
    CopyMemory Address, VarPtr(Value), 4
End Sub

Public Sub PortSetLongLong(ByVal Address As LongPtr, ByVal Value As LongLong)
    CopyMemory Address, VarPtr(Value), 8
End Sub
