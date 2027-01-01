Attribute VB_Name = "SysLin"
' The Linux side of std-lib: memory, console output, threads, locks and the end of the process, over
' the C library (libc.so.6). Only std-lib sees these names (Internal= in LinLib.ube). win-lib has a
' module with the same procedures.
Option Explicit

Public ErrorBox As LongLong        ' Boxes.ShowErrorBox once the program has windows, else 0
Public BeforeExit As LongLong      ' called once when the program ends, 0 for nothing (SysKeys)
Public EndCatcher As LongLong      ' SysEvents.EndCame once SysInfo catches SIGHUP and SIGTERM, else 0
Public EndNext As LongLong         ' what asks the forms then (XEvents.OnSignal)
Public EndState As Long            ' a signal asked the program to end: 1 nobody has been asked yet, 2 forms or SysInfo's events are asked now, 3 all agreed; 0 none did
Private mEndTimer As LongLong      ' SysEndIn's timer of the system
Private mEndTimed As Boolean
Private Type SigEvent                  ' struct sigevent: its way is SIGEV_SIGNAL (0)
    Value As LongLong
    Signal As LongLong
    Rest1 As LongLong
    Rest2 As LongLong
    Rest3 As LongLong
    Rest4 As LongLong
    Rest5 As LongLong
    Rest6 As LongLong
End Type
Private Type TimerTimes                ' struct itimerspec
    EverySeconds As LongLong
    EveryNanoseconds As LongLong
    Seconds As LongLong
    Nanoseconds As LongLong
End Type
Private Declare Function CSignal Lib "libc.so.6" Alias "signal" (ByVal Number As Long, ByVal Handler As LongPtr) As LongPtr
Private Declare Function isatty Lib "libc.so.6" (ByVal Fd As Long) As Long
Private Declare Function fstat Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr) As Long

Private Declare Function malloc Lib "libc.so.6" (ByVal Bytes As LongPtr) As LongPtr
Private Declare Function calloc Lib "libc.so.6" (ByVal Count As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Sub free Lib "libc.so.6" (ByVal Address As LongPtr)
Private Declare Function CWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, _
    ByVal Count As LongPtr) As LongPtr
Private Declare Function CPoll Lib "libc.so.6" Alias "poll" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Sub CExit Lib "libc.so.6" Alias "_exit" (ByVal Code As Long)
Private Declare Function pthread_attr_init Lib "libc.so.6" (ByVal Attr As LongPtr) As Long
Private Declare Function pthread_attr_setstacksize Lib "libc.so.6" (ByVal Attr As LongPtr, ByVal Size As LongPtr) As Long
Private Declare Function pthread_attr_destroy Lib "libc.so.6" (ByVal Attr As LongPtr) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ByVal ThreadOut As LongPtr, ByVal Attr As LongPtr, _
    ByVal Entry As LongPtr, ByVal Argument As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongPtr, ByVal ResultOut As LongPtr) As Long
Private Declare Function pthread_detach Lib "libc.so.6" (ByVal Thread As LongPtr) As Long
Private Declare Function pthread_tryjoin_np Lib "libc.so.6" (ByVal Thread As LongPtr, ByVal ResultOut As LongPtr) As Long
Private Declare Function sched_yield Lib "libc.so.6" () As Long
Private Const THEMES As Long = 1                   ' the handle of "uxtheme" (no address)
Public ThemeEntry As LongLong                       ' Styles.SetWindowTheme, from the first window on: a program without windows has nothing of the looks
Private Declare Function dlopen Lib "libc.so.6" (ByVal File As LongPtr, ByVal Mode As Long) As LongPtr
Private Declare Function dlsym Lib "libc.so.6" (ByVal Handle As LongPtr, ByVal Symbol As LongPtr) As LongPtr
Private Declare Function dladdr Lib "libc.so.6" (ByVal Address As LongPtr, ByVal Info As LongPtr) As Long
Private Declare Function ErrnoAt Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Private Declare Function access Lib "libc.so.6" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function CRaise Lib "libc.so.6" Alias "raise" (ByVal Signal As Long) As Long
Private Declare Function gettid Lib "libc.so.6" () As Long
Private Declare Function pthread_key_create Lib "libc.so.6" (ByVal KeyOut As LongPtr, ByVal Destructor As LongPtr) As Long
Private Declare Function pthread_setspecific Lib "libc.so.6" (ByVal Key As Long, ByVal Value As LongPtr) As Long
Private Declare Function pthread_getspecific Lib "libc.so.6" (ByVal Key As Long) As LongPtr
Private Declare Function localtime_r Lib "libc.so.6" (ByVal Timer As LongPtr, ByVal Tm As LongPtr) As LongPtr
Private Declare Function mktime Lib "libc.so.6" (ByVal Tm As LongPtr) As LongLong
Private Declare Function clock_settime Lib "libc.so.6" (ByVal Clock As Long, ByVal Ts As LongPtr) As Long
Private Declare Function getenv Lib "libc.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function clock_gettime Lib "libc.so.6" (ByVal Clock As Long, ByVal Ts As LongPtr) As Long
Private Declare Function syscall Lib "libc.so.6" (ByVal Number As LongLong, ByVal A1 As LongLong, _
    ByVal A2 As LongLong, ByVal A3 As LongLong, ByVal A4 As LongLong) As LongLong

Private Declare Function getpid Lib "libc.so.6" () As Long
Private Declare Function getrlimit Lib "libc.so.6" (ByVal Resource As Long, ByVal Limits As LongPtr) As Long
Private Declare Function setrlimit Lib "libc.so.6" (ByVal Resource As Long, ByVal Limits As LongPtr) As Long
Private Declare Function strlen Lib "libc.so.6" (ByVal S As LongPtr) As LongPtr
Private Declare Function pthread_self Lib "libc.so.6" () As LongPtr
Private Declare Function pthread_getattr_np Lib "libc.so.6" (ByVal Thread As LongPtr, ByVal Attr As LongPtr) As Long
Private Declare Function pthread_attr_getstack Lib "libc.so.6" (ByVal Attr As LongPtr, ByVal AddressOut As LongPtr, ByVal SizeOut As LongPtr) As Long
Private Declare Function sigaltstack Lib "libc.so.6" (ByVal NewStack As LongPtr, ByVal OldStack As LongPtr) As Long
Private Declare Function sigaction Lib "libc.so.6" (ByVal Number As Long, ByVal NewAction As LongPtr, ByVal OldAction As LongPtr) As Long
Private Declare Function CPause Lib "libc.so.6" Alias "pause" () As Long

Private Const STDOUT As Long = 1
Private Const STDERR As Long = 2
Private Const THREAD_STACK As LongLong = 16777216   ' as on Windows; only used pages take memory
Private Const FAULT_STACK As Long = 32768
Private Const ATTR_BYTES As Long = 64               ' pthread_attr_t is 56 bytes on x86-64
Private Const RTLD_NOW As Long = 2
Private Const SYS_FUTEX As LongLong = 202
Private Const FUTEX_WAIT_PRIVATE As LongLong = 128
Private Const FUTEX_WAKE_PRIVATE As LongLong = 129
Private Const CLOCK_MONOTONIC As Long = 1

Private ArgCount As LongLong     ' main's argc and argv, kept by SysStart (read only afterwards)
Private ArgList As LongLong
Private EnvFirst As LongLong     ' where the texts of the environment start, and the last one's place (SysStart: read only afterwards)
Private EnvEnd As LongLong
Private CollateAt As LongLong        ' CollatePart's row, once it is known
Private RowAt(0 To 2) As LongLong    ' LocaleRow's results, and the place of the names of the dates' language; every thread
Private NamesAt As LongLong          ' would find the same
Private OutGate As Long          ' WriteTo
Private TlsKey As Long           ' the thread's slot, set by SysTlsStart (read only afterwards)

' At the start of the program, before any other code: keeps argc and argv for SysCommandLine.
Public Sub SysStart(ByVal Argc As LongLong, ByVal Argv As LongLong)
    Dim p As LongLong
    ArgCount = Argc
    ArgList = Argv
    ' (a component whose program does not tell)
    If Argv = 0 Then Exit Sub
    p = Argv + Argc * 8 + 8
    EnvFirst = MemLongLong(p)
    Do While MemLongLong(p) <> 0
        EnvEnd = MemLongLong(p) + 1
        p = p + 8
    Loop
End Sub

' Command$ (00-foundations.md "Command$"): Linux has no command line, only argv, so the text is made
' again: arguments 1 to n joined with single spaces, each one that is empty or holds a space, tab or "
' quoted as Windows quotes it (a " inside as \", backslashes before a " doubled), so that splitting it
' gives the same pieces on both systems.
Public Function SysCommandLine() As String
    Dim k As LongLong, a As String, r As String, i As LongLong, u As String, bs As LongLong, q As String
    For k = 1 To ArgCount - 1
        a = Utf16Of(MemLongLong(ArgList + k * 8))
        If k > 1 Then r = r & " "
        If a = "" Or InStr(1, a, " ") > 0 Or InStr(1, a, vbTab) > 0 Or InStr(1, a, """") > 0 Then
            q = """"
            bs = 0
            For i = 1 To Len(a)
                u = Mid$(a, i, 1)
                If u = "\" Then
                    bs = bs + 1
                Else
                    If u = """" Then
                        q = q & String$(bs * 2 + 1, "\") & """"
                    Else
                        q = q & String$(bs, "\") & u
                    End If
                    bs = 0
                End If
            Next
            r = r & q & String$(bs * 2, "\") & """"
        Else
            r = r & a
        End If
    Next
    SysCommandLine = r
End Function

' The UTF-8 text at Address (ending with a zero byte) as a String; a bad sequence gives U+FFFD.
Public Function Utf16Of(ByVal Address As LongLong) As String
    Dim n As LongLong, i As LongLong, r As LongLong, o As LongLong, b As Long, cp As Long, need As Long, j As Long, c As Long
    Do While MemByte(Address + n) <> 0
        n = n + 1
    Loop
    r = StrAlloc(n * 2)
    Do While i < n
        b = MemByte(Address + i)
        i = i + 1
        need = 0
        If b < 128 Then
            cp = b
        ElseIf b >= 194 And b <= 223 Then
            cp = b And 31: need = 1
        ElseIf b >= 224 And b <= 239 Then
            cp = b And 15: need = 2
        ElseIf b >= 240 And b <= 244 Then
            cp = b And 7: need = 3
        Else
            cp = &HFFFD&
        End If
        For j = 1 To need
            If i >= n Then cp = &HFFFD&: Exit For
            c = MemByte(Address + i)
            If c < 128 Or c > 191 Then cp = &HFFFD&: Exit For
            cp = cp * 64 + (c And 63)
            i = i + 1
        Next
        If need = 2 And cp <> &HFFFD& And (cp < 2048 Or (cp >= &HD800& And cp <= &HDFFF&)) Then cp = &HFFFD&
        If need = 3 And cp <> &HFFFD& And (cp < 65536 Or cp > &H10FFFF) Then cp = &HFFFD&
        If cp >= 65536 Then
            cp = cp - 65536
            MemInteger(r + o * 2) = &HD800& + cp \ 1024 - 65536
            MemInteger(r + o * 2 + 2) = &HDC00& + (cp And 1023) - 65536
            o = o + 2
        Else
            If cp > 32767 Then MemInteger(r + o * 2) = cp - 65536 Else MemInteger(r + o * 2) = cp
            o = o + 1
        End If
    Loop
    MemLongLong(r - 8) = o * 2
    MemInteger(r + o * 2) = 0
    Utf16Of = StrTake(r)
End Function

' Memory filled with zeros; 0 when there is none.
Public Function SysAlloc(ByVal Bytes As LongLong) As LongLong
    SysAlloc = calloc(1, Bytes)
End Function

' The same, not filled in.
Public Function SysAllocRaw(ByVal Bytes As LongLong) As LongLong
    SysAllocRaw = malloc(Bytes)
End Function

' The block a thread keeps its own things in (Runtime.ThreadBlockNew).
Public Function SysBlockNew(ByVal Bytes As LongLong) As LongLong
    SysBlockNew = calloc(1, Bytes)
End Function

Public Sub SysBlockFree(ByVal Block As LongLong)
    SysFree Block
End Sub

Public Sub SysFree(ByVal Address As LongLong)
    If Address <> 0 Then free Address
End Sub

Public Sub SysWriteOut(ByVal Text As String)
    WriteTo STDOUT, Text
End Sub

Public Sub SysWriteErr(ByVal Text As String)
    WriteTo STDERR, Text
End Sub

' Debug.Print of a debug build: to standard error.
Public Sub SysDebugText(ByVal Text As String)
    SysWriteErr Text
End Sub

' Stops in the debugger that watches this program. False: none does.
Public Function SysDebugBreak() As Boolean
    If Val(SysOwnState("TracerPid:")) = 0 Then Exit Function
    CRaise 5                ' SIGTRAP
    SysDebugBreak = True
End Function

' The console's line end: LF on Linux (vb6-lang/25-console.md).
Public Function SysLineEnd() As String
    SysLineEnd = vbLf
End Function

' One text at a time, so lines from several threads do not mix (OutGate: 0 free, 1 taken, 2 taken and others wait).
Private Sub WriteTo(ByVal Fd As Long, ByVal Text As String)
    Dim buf As LongLong, n As LongLong, done As LongLong, w As LongLong, p As LongLong, ok As Boolean, rc As Long
    If StrLenB(StrPtr(Text)) = 0 Then Exit Sub
    buf = Utf8Of(Text, n)
    If AtomicCompareExchange(OutGate, 1, 0) <> 0 Then
        Do While AtomicExchange(OutGate, 2) <> 0
            ok = SysWaitWhile(VarPtr(OutGate), 2, -1)
        Loop
    End If
    Do While done < n
        w = CWrite(Fd, buf + done, n - done)
        If w > 0 Then
            done = done + w
        ElseIf w = 0 Then
            Exit Do
        ElseIf SysLastError() = 11 Then
            ' (EAGAIN: an output that does not wait by itself)
            p = Fd Or 17179869184^                      ' a pollfd: the descriptor, and POLLOUT above it
            rc = CPoll(VarPtr(p), 1, -1)
        ElseIf SysLastError() <> 4 Then
            Exit Do
        End If
    Loop
    If AtomicExchange(OutGate, 0) = 2 Then SysWakeAll VarPtr(OutGate)
    MemFree buf
End Sub

' Text as UTF-8 in new memory (MemFree it), with a zero byte after its Bytes bytes. A surrogate without
' its partner becomes U+FFFD, as on Windows.
Public Function Utf8Of(ByVal Text As String, ByRef Bytes As LongLong) As LongLong
    Dim units As LongLong, src As LongLong, buf As LongLong, n As LongLong, i As LongLong
    Dim u As Long, u2 As Long, cp As Long
    units = StrLenB(StrPtr(Text)) \ 2
    src = StrPtr(Text)
    buf = MemAlloc(units * 3 + 1)
    Do While i < units
        u = MemInteger(src + i * 2) And &HFFFF&
        i = i + 1
        If u < 128 Then
            MemByte(buf + n) = u
            n = n + 1
        ElseIf u < 2048 Then
            MemByte(buf + n) = 192 Or (u \ 64)
            MemByte(buf + n + 1) = 128 Or (u And 63)
            n = n + 2
        Else
            cp = u
            If u >= &HD800& And u <= &HDBFF& And i < units Then
                u2 = MemInteger(src + i * 2) And &HFFFF&
                If u2 >= &HDC00& And u2 <= &HDFFF& Then
                    cp = 65536 + (u - &HD800&) * 1024 + (u2 - &HDC00&)
                    i = i + 1
                End If
            End If
            If cp >= &HD800& And cp <= &HDFFF& Then cp = &HFFFD&
            If cp < 65536 Then
                MemByte(buf + n) = 224 Or (cp \ 4096)
                MemByte(buf + n + 1) = 128 Or ((cp \ 64) And 63)
                MemByte(buf + n + 2) = 128 Or (cp And 63)
                n = n + 3
            Else
                MemByte(buf + n) = 240 Or (cp \ 262144)
                MemByte(buf + n + 1) = 128 Or ((cp \ 4096) And 63)
                MemByte(buf + n + 2) = 128 Or ((cp \ 64) And 63)
                MemByte(buf + n + 3) = 128 Or (cp And 63)
                n = n + 4
            End If
        End If
    Loop
    MemByte(buf + n) = 0
    Bytes = n
    Utf8Of = buf
End Function

' ---- the libraries of a program's Declares (00-foundations.md "Declare statements")

' Loads library Name (it stays loaded): 0 and its handle, or VB6's error number. The name as given
' first; one without an extension then as name.so and libname.so (the counterpart of Windows adding
' ".dll"). A missing file is 53, also in a missing folder, as LoadLibraryW reports it on Windows; a file
' that is there but does not load is 48.
Public Function SysLoadLibrary(ByVal Name As String, ByRef Handle As LongLong) As Long
    Dim slash As LongLong, folder As String, base As String
    If ProjectStyled <> 0 Then
        ' (the look of a window is the library's own work here: Styles.SetWindowTheme)
        base = LCase$(Name)
        If base = "uxtheme" Or base = "uxtheme.dll" Then Handle = THEMES: Exit Function
    End If
    Handle = OpenLib(Name)
    If Handle <> 0 Then Exit Function
    slash = InStrRev(Name, "/")
    folder = Left$(Name, slash)
    base = Mid$(Name, slash + 1)
    If InStr(1, base, ".") = 0 And base <> "" Then
        Handle = OpenLib(Name & ".so")
        If Handle <> 0 Then Exit Function
        Handle = OpenLib(folder & "lib" & base & ".so")
        If Handle <> 0 Then Exit Function
    End If
    If slash > 0 And PathExists(Name) Then SysLoadLibrary = 48 Else SysLoadLibrary = 53
End Function

Private Function OpenLib(ByVal Name As String) As LongLong
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Name, n)
    OpenLib = dlopen(b, RTLD_NOW)
    MemFree b
End Function

Private Function PathExists(ByVal Path As String) As Boolean
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Path, n)
    PathExists = (access(b, 0) = 0)
    MemFree b
End Function

' The address of Name in the library Handle, or 0 (Linux has no ordinals, so an ordinal finds nothing).
Public Function SysProcAddress(ByVal Handle As LongLong, ByVal Name As String, ByVal Ordinal As LongLong) As LongLong
    Dim b As LongLong, n As LongLong
    If Ordinal <> 0 Then Exit Function
    If ProjectStyled <> 0 Then
        If Handle = THEMES Then
            If Name = "SetWindowTheme" Then SysProcAddress = ThemeEntry
            Exit Function
        End If
    End If
    b = Utf8Of(Name, n)
    SysProcAddress = dlsym(Handle, b)
    MemFree b
End Function

' The file of the library that has the address At, and where that library is in memory.
Public Function SysLibraryAt(ByVal At As LongLong, ByRef Base As LongLong) As String
    Dim d(0 To 3) As LongLong                       ' Dl_info
    If dladdr(At, VarPtr(d(0))) = 0 Or d(0) = 0 Then Exit Function
    SysLibraryAt = Utf16Of(d(0))
    Base = d(1)
End Function

' errno of the thread, for Err.LastDllError.
Public Function SysLastError() As Long
    SysLastError = MemLong(ErrnoAt())
End Function

Public Function SysHasStdErr() As Boolean
    SysHasStdErr = True
End Function

' An error that ends the program: to standard error, and in a box when the program has windows and nobody reads that: it was not started in
' a terminal or by a program that listens.
Public Sub SysShowError(ByVal LineText As String, ByVal BoxText As String)
    SysWriteErr LineText & vbLf
    If ErrorBox <> 0 Then If Not IsRead(2) Then ObjDefault ErrorBox, StrPtr(BoxText), 0
End Sub

' A terminal or a pipe.
Private Function IsRead(ByVal Fd As Long) As Boolean
    Dim st(0 To 17) As LongLong
    IsRead = (isatty(Fd) <> 0)
    If Not IsRead Then If fstat(Fd, VarPtr(st(0))) = 0 Then IsRead = ((MemLong(VarPtr(st(3))) And 61440) = 4096)      ' (st_mode: S_IFIFO)
End Function

' Ends the process at once (also when several threads end it together).
Public Sub SysExit(ByVal Code As Long)
    Dim proc As LongLong
    proc = AtomicExchange(BeforeExit, 0)
    If proc <> 0 Then ObjDefault proc, 0, 0
    CExit Code
End Sub

' ---- the stack and faults (Runtime "out of stack space", "a fault")

' The lowest and the highest address of the thread's stack. The first thread's grows until the limit of the system, usually 8 MB: it is
' raised to what every other thread of the program has. The texts of the environment lie at the top of it.
Public Sub SysStack(ByRef Last As LongLong, ByRef Top As LongLong)
    Dim a(0 To 7) As LongLong, limits(0 To 1) As LongLong, size As LongLong, rc As Long
    If gettid() = getpid() And ArgList <> 0 Then
        rc = getrlimit(3, VarPtr(limits(0)))                      ' RLIMIT_STACK: the limit, and how far it may be raised (-1: none)
        size = limits(0)
        If size >= 0 And size < THREAD_STACK Then
            size = THREAD_STACK
            If limits(1) >= 0 And limits(1) < size Then size = limits(1)
            limits(0) = size
            If setrlimit(3, VarPtr(limits(0))) <> 0 Then rc = getrlimit(3, VarPtr(limits(0))): size = limits(0)
        ElseIf size < 0 Then
            size = THREAD_STACK
        End If
        If EnvEnd = 0 Then Top = ArgList Else Top = EnvEnd + strlen(EnvEnd)
        Last = Top - size + 12288                                 ' (the program's name and the rest of a page are above Top)
    Else
        rc = pthread_getattr_np(pthread_self(), VarPtr(a(0)))
        rc = pthread_attr_getstack(VarPtr(a(0)), VarPtr(Last), VarPtr(size))
        rc = pthread_attr_destroy(VarPtr(a(0)))
        Top = Last + size
        Last = Last + 8192                                        ' (the page that guards it may be in it)
    End If
End Sub

' A thread of the program gets a small stack for OnFault, for when all of its own is used.
Public Sub SysThreadReady()
    Dim s(0 To 2) As LongLong, rc As Long
    s(0) = SysAllocRaw(FAULT_STACK)
    If s(0) = 0 Then Exit Sub
    s(2) = FAULT_STACK
    rc = sigaltstack(VarPtr(s(0)), 0)
End Sub

Public Sub SysThreadLeave()
    Dim s(0 To 2) As LongLong, old(0 To 2) As LongLong, rc As Long
    s(1) = 2                                                      ' SS_DISABLE
    rc = sigaltstack(VarPtr(s(0)), VarPtr(old(0)))
    If rc = 0 And (old(1) And 2) = 0 Then SysFree old(0)
End Sub

' SIGSEGV, SIGBUS, SIGFPE and SIGILL, unless something handles them already.
Public Sub SysFaultStart()
    Dim a(0 To 18) As LongLong, old(0 To 18) As LongLong, k As Long, n As Long, rc As Long
    For k = 1 To 4
        n = Choose4(k)
        If sigaction(n, 0, VarPtr(old(0))) = 0 And old(0) = 0 Then
            a(0) = AddressOf OnFault
            a(17) = &H48000004                                    ' SA_NODEFER, SA_ONSTACK, SA_SIGINFO
            rc = sigaction(n, VarPtr(a(0)), 0)
        End If
    Next
End Sub

Private Function Choose4(ByVal K As Long) As Long
    Select Case K
    Case 1: Choose4 = 11
    Case 2: Choose4 = 7
    Case 3: Choose4 = 8
    Case 4: Choose4 = 4
    End Select
End Function

' Info: siginfo_t. Context: ucontext_t, which says where the thread goes on.
Public Sub OnFault(ByVal Number As Long, ByVal Info As LongLong, ByVal Context As LongLong)
    Dim access As LongLong
    If Not FaultFirst() Then Exit Sub
    access = -1
    ' (128, SI_KERNEL: the address is no address at all, and not told)
    If (Number = 11 Or Number = 7) And MemLong(Info + 8) <> 128 Then access = MemLongLong(Info + 16)
    MemLongLong(Context + 160) = FaultNote(MemLongLong(Context + 168), access, MemLongLong(Context + 160), False)       ' rsp
    MemLongLong(Context + 168) = AddressOf FaultOver              ' rip
End Sub

Public Sub FaultOver()
    FaultEnd
End Sub

' Bytes: the text and its Length, Units: the same as a String.
Public Sub SysShowFault(ByVal Bytes As LongLong, ByVal Length As Long, ByVal Units As LongLong)
    Dim n As LongLong
    MemByte(Bytes + Length) = 10
    n = CWrite(STDERR, Bytes, Length + 1)
    If ErrorBox <> 0 Then If Not IsRead(2) Then ObjDefault ErrorBox, Units, 0
End Sub

' Ends the program at once, with exit code 1.
Public Sub SysAbandon()
    SysExit 1
End Sub

' The signal Number comes in so many milliseconds; 0: not at all. The program has to be gone by then, for a signal that comes while EndState is not 0
' ends it. In a signal's handler too: nothing here may take a lock or memory. So no array: its memory comes from malloc, whose lock the interrupted
' code may hold, and then the program waits for itself.
Public Sub SysEndIn(ByVal Number As Long, ByVal Milliseconds As Long)
    Dim e As SigEvent, t As TimerTimes, rc As LongLong
    If Not mEndTimed Then
        If Milliseconds = 0 Then Exit Sub
        e.Signal = Number
        If syscall(222, CLOCK_MONOTONIC, VarPtr(e), VarPtr(mEndTimer), 0) <> 0 Then Exit Sub       ' timer_create
        mEndTimed = True
    End If
    t.Seconds = Milliseconds \ 1000: t.Nanoseconds = (Milliseconds Mod 1000) * 1000000
    rc = syscall(223, mEndTimer, 0, VarPtr(t), 0)           ' timer_settime
End Sub

' In a signal's handler: the signal ends the program when the handler is done.
Public Sub SysEndNow(ByVal Number As Long)
    Dim was As LongLong
    was = CSignal(Number, 0)                                ' SIG_DFL
    CRaise Number
End Sub

' What the system's functions left for the code that a signal's handler interrupts, which has to find it again.
Public Property Get SysErrno() As Long
    SysErrno = MemLong(ErrnoAt())
End Property

Public Property Let SysErrno(ByVal Value As Long)
    MemLong(ErrnoAt()) = Value
End Property

Public Sub SysPause()
    Dim rc As Long
    rc = CPause()
End Sub

' Starts a thread at Entry with Argument; returns its id, or 0.
Public Function SysThreadCreate(ByVal Entry As LongLong, ByVal Argument As LongLong) As LongLong
    Dim attr As LongLong, tid As LongLong, rc As Long
    attr = SysAlloc(ATTR_BYTES)
    If attr = 0 Then Exit Function
    If pthread_attr_init(attr) = 0 Then
        rc = pthread_attr_setstacksize(attr, THREAD_STACK)
        rc = pthread_create(VarPtr(tid), attr, Entry, Argument)
        If rc <> 0 Then tid = 0
        rc = pthread_attr_destroy(attr)
    End If
    SysFree attr
    SysThreadCreate = tid
End Function

Public Sub SysThreadWait(ByVal Handle As LongLong)
    Dim rc As Long
    rc = pthread_join(Handle, 0)
End Sub

' Nobody will wait for it.
Public Sub SysThreadForget(ByVal Handle As LongLong)
    Dim rc As Long
    rc = pthread_detach(Handle)
End Sub

' True when the thread has ended (does not wait); it is then joined, and everything it held is given back.
Public Function SysThreadDone(ByVal Handle As LongLong) As Boolean
    SysThreadDone = (pthread_tryjoin_np(Handle, 0) = 0)
End Function

' pthread_join or pthread_tryjoin_np already gave back everything the thread held.
Public Sub SysThreadClose(ByVal Handle As LongLong)
End Sub

' A lock is a LongLong variable that starts as 0. It is held for a few instructions only, so a
' waiting thread gives up its turn instead of sleeping.
Public Sub SysLockEnter(ByRef LockVar As LongLong)
    Dim rc As Long
#If LockCheck Then
    LockBegins VarPtr(LockVar)
#End If
    Do While AtomicCompareExchange(LockVar, 1, 0) <> 0
        rc = sched_yield()
    Loop
End Sub

' True: this thread has it now; it does not wait.
Public Function SysLockTry(ByRef LockVar As LongLong) As Boolean
    SysLockTry = (AtomicCompareExchange(LockVar, 1, 0) = 0)
#If LockCheck Then
    If SysLockTry Then LockBegins VarPtr(LockVar)
#End If
End Function

Public Sub SysLockLeave(ByRef LockVar As LongLong)
    Dim old As LongLong
#If LockCheck Then
    LockOver
#End If
    old = AtomicExchange(LockVar, 0)
End Sub

' The same for a lock kept in memory at Address (8 bytes that start as 0).
Public Sub SysLockEnterAt(ByVal Address As LongLong)
    Dim rc As Long
#If LockCheck Then
    LockBegins Address
#End If
    Do While AtomicCompareExchange(MemLongLong(Address), 1, 0) <> 0
        rc = sched_yield()
    Loop
End Sub

Public Sub SysLockLeaveAt(ByVal Address As LongLong)
    Dim old As LongLong
#If LockCheck Then
    LockOver
#End If
    old = AtomicExchange(MemLongLong(Address), 0)
End Sub

' ---- waiting for a thread

' The system's number of the calling thread.
Public Function SysThreadId() As Long
    SysThreadId = gettid()
End Function

' The thread's block in the thread's own slot (AddressOf callbacks, which may come on any thread, find it
' there: Runtime.CallbackBlock). Destructor is called with the slot's value when a thread ends while
' the slot is not 0.
Public Sub SysTlsStart(ByVal Destructor As LongLong)
    If pthread_key_create(VarPtr(TlsKey), Destructor) <> 0 Then SysExit 1
End Sub

Public Sub SysTlsSet(ByVal Block As LongLong)
    pthread_setspecific TlsKey, Block
End Sub

' (Windows' components have a heap of their own.)
Public Sub SysOwnHeap()
End Sub

' Milliseconds since midnight, local time.
Public Function SysTimeOfDay() As Long
    Dim ts(0 To 1) As LongLong, tm(0 To 15) As Long, rc As Long, p As LongLong
    rc = clock_gettime(0, VarPtr(ts(0)))        ' CLOCK_REALTIME
    p = localtime_r(VarPtr(ts(0)), VarPtr(tm(0)))
    SysTimeOfDay = ((tm(2) * 60 + tm(1)) * 60 + tm(0)) * 1000 + ts(1) \ 1000000
End Function

' Local time: the year, month, day, hour, minute, second and millisecond, Longs at Fields.
Public Sub SysClock(ByVal Fields As LongLong)
    Dim ts(0 To 1) As LongLong, tm(0 To 15) As Long, rc As Long, p As LongLong
    rc = clock_gettime(0, VarPtr(ts(0)))
    p = localtime_r(VarPtr(ts(0)), VarPtr(tm(0)))
    MemLong(Fields) = tm(5) + 1900
    MemLong(Fields + 4) = tm(4) + 1
    MemLong(Fields + 8) = tm(3)
    MemLong(Fields + 12) = tm(2)
    MemLong(Fields + 16) = tm(1)
    If tm(0) > 59 Then tm(0) = 59                   ' (a leap second)
    MemLong(Fields + 20) = tm(0)
    MemLong(Fields + 24) = ts(1) \ 1000000
End Sub

' Sets the system's clock to that local time: 0, 70 when the user may not, or 5.
Public Function SysSetClock(ByVal Fields As LongLong) As Long
    Dim ts(0 To 1) As LongLong, tm(0 To 15) As Long
    tm(5) = MemLong(Fields) - 1900
    tm(4) = MemLong(Fields + 4) - 1
    tm(3) = MemLong(Fields + 8)
    tm(2) = MemLong(Fields + 12)
    tm(1) = MemLong(Fields + 16)
    tm(0) = MemLong(Fields + 20)
    tm(8) = -1                                      ' summer time or not: as the zone's rules say
    ts(0) = mktime(VarPtr(tm(0)))
    ts(1) = CLngLng(MemLong(Fields + 24)) * 1000000
    If clock_settime(0, VarPtr(ts(0))) = 0 Then Exit Function
    If MemLong(ErrnoAt()) = 1 Then SysSetClock = 70 Else SysSetClock = 5      ' EPERM
End Function

' ---- the user's locale (00-foundations.md "Locale")

' The locale of numbers (0), money (1) or dates (2) by its variable: LC_ALL, else the category's own, else LANG. Gives the place of
' its row in LOCALE_ROWS, from 1; a name that is not there takes its language, else en_US.
Private Function LocaleRow(ByVal Category As Long) As LongLong
    LocaleRow = RowAt(Category)
    If LocaleRow > 0 Then Exit Function
    Select Case Category
    Case 0: LocaleRow = FindLocale("LC_NUMERIC", LOCALE_ROWS)
    Case 1: LocaleRow = FindLocale("LC_MONETARY", LOCALE_ROWS)
    Case Else: LocaleRow = FindLocale("LC_TIME", LOCALE_ROWS)
    End Select
    RowAt(Category) = LocaleRow
End Function

' The user's locale by the variable of a category, in Rows of the form # name | ...: where its row starts.
Private Function FindLocale(Variable As String, Rows As String) As LongLong
    Dim s As String, i As LongLong, extra As String, tongue As String
    s = SysEnvironment("LC_ALL")
    If s = "" Then s = SysEnvironment(Variable)
    If s = "" Then s = SysEnvironment("LANG")
    i = InStr(1, s, "@")
    If i > 0 Then extra = Mid$(s, i): s = Left$(s, i - 1)
    i = InStr(1, s, ".")
    If i > 0 Then s = Left$(s, i - 1)
    ' the locales of the Chinese dialects are those of the places
    Select Case s
    Case "cmn_TW", "hak_TW", "nan_TW", "lzh_TW": s = "zh_TW"
    Case "yue_HK": s = "zh_HK"
    Case "wuu_CN": s = "zh_CN"
    End Select
    i = InStr(1, s, "_")
    If i > 0 Then tongue = Left$(s, i - 1) Else tongue = s
    If s <> "" And s <> "C" And s <> "POSIX" And tongue <> "en" Then
        FindLocale = InStr(1, Rows, "#" & s & extra & "|")
        If FindLocale = 0 Then FindLocale = InStr(1, Rows, "#" & s & "|")
        If FindLocale = 0 Then FindLocale = InStr(1, Rows, "#" & tongue & "_" & UCase$(tongue) & "|")
        If FindLocale = 0 Then FindLocale = InStr(1, Rows, "#" & tongue & "_")
        If FindLocale = 0 Then FindLocale = InStr(1, Rows, "#" & tongue & "|")
    ElseIf tongue = "en" Then
        FindLocale = InStr(1, Rows, "#" & s & "|")
    End If
    If FindLocale = 0 Then FindLocale = InStr(1, Rows, "#en_US|")
End Function

' ---- the user's order of text (TextOrder.bas), by LC_ALL, LC_COLLATE or LANG

' Unit K (from 0) after the name in the user's row of TEXT_LOCALES, less 33.
Private Function CollatePart(ByVal K As Long) As Long
    Dim p As LongLong
    p = AtomicAdd(CollateAt, 0)
    If p = 0 Then
        p = InStr(FindLocale("LC_COLLATE", TEXT_LOCALES), TEXT_LOCALES, "|")
        p = AtomicExchange(CollateAt, p) * 0 + p
    End If
    CollatePart = AscW(Mid$(TEXT_LOCALES, p + 1 + K, 1)) - 33
End Function

' The user's LCID; 4096 for a locale without one of its own.
Public Function SysTextLcid() As Long
    SysTextLcid = CollatePart(0) * 32768 + CollatePart(1)
End Function

' The LCID of the language of messages, by LC_ALL, LC_MESSAGES or LANG.
Public Function SysMessageLcid() As Long
    Dim p As LongLong
    p = InStr(FindLocale("LC_MESSAGES", TEXT_LOCALES), TEXT_LOCALES, "|")
    SysMessageLcid = (AscW(Mid$(TEXT_LOCALES, p + 1, 1)) - 33) * 32768 + AscW(Mid$(TEXT_LOCALES, p + 2, 1)) - 33
End Function

' The number of the user's order.
Public Function SysTextOrder() As Long
    SysTextOrder = CollatePart(2)
End Function

' The key of a text in an order without a table: here every order has one.
Public Function SysTextKey(ByVal S As LongLong, ByVal Order As Long) As LongLong
    RaiseNumber 5
End Function

' Part K (from 0) of the text at P that ends before Last; the parts end with | or with a # or ~.
Private Function PartOf(ByVal P As LongLong, ByVal Last As LongLong, ByVal K As Long) As String
    Dim q As LongLong, u As Long
    Do
        q = P
        Do While q < Last
            u = MemInteger(q)
            If u = 124 Or u = 35 Or u = 126 Then Exit Do
            q = q + 2
        Loop
        If K = 0 Then Exit Do
        If q >= Last Or u <> 124 Then Exit Function
        P = q + 2
        K = K - 1
    Loop
    If q > P Then PartOf = StrRepeatUnit((q - P) \ 2, 32): MemCopy StrPtr(PartOf), P, q - P
End Function

Private Function RowPart(ByVal Category As Long, ByVal K As Long) As String
    Dim p As LongLong
    p = StrPtr(LOCALE_ROWS)
    RowPart = PartOf(p + LocaleRow(Category) * 2, p + Len(LOCALE_ROWS) * 2, K)
End Function

' Digit K (from 1) of a row.
Private Function RowDigit(ByVal Category As Long, ByVal K As Long) As String
    RowDigit = Mid$(RowPart(Category, 1), K, 1)
End Function

Private Function RowMark(ByVal Category As Long, ByVal K As Long) As String
    RowMark = Mid$(RowPart(Category, 2), K, 1)
    If RowMark = ChrW$(164) Then RowMark = ""
End Function

' Name K of the dates' language: from 0 the days, 7 the months, 19 the short days, 26 the short months, 38 the months after a day.
Private Function LocaleName(ByVal K As Long) As String
    Dim p As LongLong, last As LongLong, n As Long, s As String
    ' (the place is kept from the start, whichever copy of the constant StrPtr gives)
    last = StrPtr(LOCALE_NAMES)
    p = last + NamesAt
    If NamesAt = 0 Then
        n = RowPart(2, 12)
        Do
            If MemInteger(p) = 126 Then
                If n = 0 Then Exit Do
                n = n - 1
            End If
            p = p + 2
        Loop
        p = p + 2
        NamesAt = p - last
    End If
    last = last + Len(LOCALE_NAMES) * 2
    LocaleName = PartOf(p, last, K)
    If K >= 19 And K < 38 And Len(LocaleName) = 1 Then
        If LocaleName >= "1" And LocaleName <= "9" Then LocaleName = Left$(PartOf(p, last, K - 19), LocaleName)
    End If
End Function

' A text of the user's locale by its number in Windows (LCTYPE), "" when there is none.
Public Function SysLocale(ByVal What As Long) As String
    Select Case What
    Case &H5C
        SysLocale = RowPart(2, 0)
        If InStr(1, SysLocale, "_") > 0 Then SysLocale = Replace(SysLocale, "_", "-")
    Case &HE: SysLocale = RowMark(0, 1)
    Case &HF: SysLocale = RowMark(0, 2)
    Case &H16: SysLocale = RowMark(1, 3)
    Case &H17: SysLocale = RowMark(1, 4)
    Case &H10: SysLocale = RowDigit(0, 1)
    Case &H11: SysLocale = RowDigit(0, 2)
    Case &H12: SysLocale = RowDigit(0, 3)
    Case &H1010: SysLocale = RowDigit(0, 4)
    Case &H18: SysLocale = RowDigit(1, 5)
    Case &H19: SysLocale = RowDigit(1, 6)
    Case &H1B: SysLocale = RowDigit(1, 7)
    Case &H1C: SysLocale = CStr(CLng("&H" & RowDigit(1, 8)))
    Case &H1005: SysLocale = RowDigit(2, 9)
    Case &H51
        SysLocale = RowPart(0, 3)
        If SysLocale = "" Then SysLocale = "-"
    Case &H14: SysLocale = RowPart(1, 4)
    Case &H1D: SysLocale = RowPart(2, 5)
    Case &H1E: SysLocale = RowPart(2, 6)
    Case &H1F: SysLocale = RowPart(2, 7)
    Case &H20: SysLocale = RowPart(2, 8)
    Case &H1003: SysLocale = RowPart(2, 9)
    Case &H28: SysLocale = RowPart(2, 10)
    Case &H29: SysLocale = RowPart(2, 11)
    Case &H2A To &H30: SysLocale = LocaleName((What - &H2A + 1) Mod 7)
    Case &H31 To &H37: SysLocale = LocaleName(19 + (What - &H31 + 1) Mod 7)
    Case &H38 To &H43: SysLocale = LocaleName(7 + What - &H38)
    Case &H44 To &H4F: SysLocale = LocaleName(26 + What - &H44)
    Case &H10000038 To &H10000043: SysLocale = LocaleName(38 + What - &H10000038)
    Case &H1009             ' the calendar: Buddhist in Thailand
        If Left$(RowPart(2, 0), 2) = "th" Then SysLocale = "7" Else SysLocale = "1"
    End Select
End Function

' A number that is another one after the user changed the settings of the locale: here they stay as they were at the start.
Public Function SysLocaleAge() As LongLong
    SysLocaleAge = 1
End Function

' The last year of the hundred that a year of two digits is in.
Public Function SysYearMax() As Long
    SysYearMax = 2049
End Function

' The first day of the week, 1 = Sunday (the table counts from Monday = 0).
Public Function SysFirstDay() As Long
    SysFirstDay = (CLng(RowDigit(2, 10)) + 1) Mod 7 + 1
End Function

' The first week of the year: 1 with 1 January, 2 the first with four days, 3 the first whole one.
Public Function SysFirstWeek() As Long
    Select Case RowDigit(2, 11)
    Case "1": SysFirstWeek = 3
    Case "2": SysFirstWeek = 2
    Case Else: SysFirstWeek = 1
    End Select
End Function

' The language of dates is Chinese, Japanese or Korean: Date$ gives the year first.
Public Function SysYearFirst() As Boolean
    Select Case Left$(RowPart(2, 0), 2)
    Case "zh", "ja", "ko": SysYearFirst = True
    End Select
End Function

' A variable of the environment as it is now, "" when it is not there.
Public Function SysEnvironment(ByVal Name As String) As String
    Dim n As LongLong, b As LongLong, p As LongLong
    b = Utf8Of(Name, n)
    p = getenv(b)
    MemFree b
    If p <> 0 Then SysEnvironment = Utf16Of(p)
End Function

' The environment that the program was started with: the system puts its texts one after the other, each with a zero byte at its end,
' and nothing changes them later (setenv makes new ones).
Public Function SysEnvFirst() As LongLong
    SysEnvFirst = EnvFirst
End Function

Public Function SysEnvEnd() As LongLong
    SysEnvEnd = EnvEnd
End Function

Public Function SysTlsGet() As LongLong
    SysTlsGet = pthread_getspecific(TlsKey)
End Function

' Milliseconds of a clock that only goes forward.
Private Function NowMs() As LongLong
    Dim ts(0 To 1) As LongLong, rc As Long
    rc = clock_gettime(CLOCK_MONOTONIC, VarPtr(ts(0)))
    NowMs = ts(0) * 1000 + ts(1) \ 1000000
End Function

' Waits while the Long at Address is Value: True once it is not, False when Milliseconds ran out first
' (-1: no limit). SysWakeAll wakes the waiters after the value has changed (a futex).
Public Function SysWaitWhile(ByVal Address As LongLong, ByVal Value As Long, ByVal Milliseconds As Long) As Boolean
    Dim deadline As LongLong, remain As LongLong, ts(0 To 1) As LongLong, rc As LongLong
    If Milliseconds >= 0 Then deadline = NowMs() + Milliseconds
    Do
        If AtomicAdd(MemLong(Address), 0) <> Value Then SysWaitWhile = True: Exit Function
        If Milliseconds < 0 Then
            rc = syscall(SYS_FUTEX, Address, FUTEX_WAIT_PRIVATE, Value, 0)
        Else
            remain = deadline - NowMs()
            If remain <= 0 Then Exit Function
            ts(0) = remain \ 1000
            ts(1) = (remain Mod 1000) * 1000000
            rc = syscall(SYS_FUTEX, Address, FUTEX_WAIT_PRIVATE, Value, VarPtr(ts(0)))
        End If
    Loop
End Function

Public Sub SysWakeAll(ByVal Address As LongLong)
    Dim rc As LongLong
    rc = syscall(SYS_FUTEX, Address, FUTEX_WAKE_PRIVATE, 2147483647, 0)
End Sub

Public Sub SysWakeOne(ByVal Address As LongLong)
    Dim rc As LongLong
    rc = syscall(SYS_FUTEX, Address, FUTEX_WAKE_PRIVATE, 1, 0)
End Sub

' A clock that only goes forward, in milliseconds.
Public Function SysMilliseconds() As LongLong
    SysMilliseconds = NowMs()
End Function
