Attribute VB_Name = "SysProc"
' The Linux side of Interaction: the environment, programs, settings. Only std-lib sees these names (Internal= in LinLib.ube).
' win-lib has a module with the same procedures.
Option Explicit

Public MessagesProc As LongLong   ' takes the messages that wait, once there is a connection to the X server
Public PartnersProc As LongLong   ' and those of the components (Partners.PartnersTurn)

Public PerThread WatchFd As Long  ' 1 + the descriptor that can be read when there is something for this thread's SysInfo objects, 0 for none
Public WatchProc As LongLong      ' and what serves it (SysEvents)

Private Declare Function CWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function readlink Lib "libc.so.6" (ByVal Path As LongPtr, ByVal Buffer As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Function getpid Lib "libc.so.6" () As Long
Private Declare Function getauxval Lib "libc.so.6" (ByVal Which As LongLong) As LongLong
Private Declare Function getuid Lib "libc.so.6" () As Long
Private Declare Function CStat Lib "libc.so.6" Alias "lstat" (ByVal Path As LongPtr, ByVal Buffer As LongPtr) As Long
Private Declare Sub openlog Lib "libc.so.6" (ByVal Ident As LongPtr, ByVal Options As Long, ByVal Facility As Long)
Private Declare Sub syslog Lib "libc.so.6" (ByVal Priority As Long, ByVal Format As LongPtr, ByVal Text As LongPtr)
Private Declare Function isatty Lib "libc.so.6" (ByVal Fd As Long) As Long
Private Declare Function sched_yield Lib "libc.so.6" () As Long
Private Declare Function sched_getaffinity Lib "libc.so.6" (ByVal Pid As Long, ByVal Size As LongPtr, ByVal Mask As LongPtr) As Long
Private Declare Function posix_spawnp Lib "libc.so.6" (ByVal Pid As LongPtr, ByVal File As LongPtr, ByVal Actions As LongPtr, _
    ByVal Attributes As LongPtr, ByVal Argv As LongPtr, ByVal Envp As LongPtr) As Long
Private Declare Function waitpid Lib "libc.so.6" (ByVal Pid As Long, ByVal Status As LongPtr, ByVal Options As Long) As Long
Private Declare Function dlsym Lib "libc.so.6" (ByVal Handle As LongPtr, ByVal Symbol As LongPtr) As LongPtr
Private Declare Function access Lib "libc.so.6" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function flock Lib "libc.so.6" (ByVal Fd As Long, ByVal Operation As Long) As Long
Private Declare Function CRename Lib "libc.so.6" Alias "rename" (ByVal Path As LongPtr, ByVal NewPath As LongPtr) As Long
Private Declare Function CMkdir Lib "libc.so.6" Alias "mkdir" (ByVal Path As LongPtr, ByVal Mode As Long) As Long

Private Const O_FOLDER As Long = &H90000           ' O_CLOEXEC, O_DIRECTORY

Private KidLock As LongLong                        ' guards Kids
Private LogName As LongLong                        ' the name openlog was given (it keeps the address)
Private Kids As LongLong                           ' the programs Shell started that may still run: nodes of (process id, next)

' ---------------------------------------------------------------- the program itself

' How many processors the program may use: those in its affinity mask.
Public Function SysProcessorCount() As Long
    Dim mask(0 To 1023) As Byte, i As Long, b As Long, n As Long
    If sched_getaffinity(0, 1024, VarPtr(mask(0))) = 0 Then
        For i = 0 To 1023
            b = mask(i)
            Do While b <> 0
                n = n + (b And 1)
                b = b \ 2
            Loop
        Next
    End If
    If n < 1 Then n = 1
    SysProcessorCount = n
End Function

' The whole path of the program's file.
Public Function SysExePath() As String
    Dim p As LongLong, b As LongLong, n As LongLong, room As LongLong
    ' of a component: its own
    If ServeInstance <> 0 Then
        SysExePath = SysLibraryAt(ServeInstance, n)
        If SysExePath <> "" Then SysExePath = SysFullPath(SysExePath): Exit Function
    End If
    p = Utf8Of("/proc/self/exe", n)
    room = 4096
    b = MemAlloc(room + 1)
    n = readlink(p, b, room)
    MemFree p
    If n < 0 Then n = 0
    MemByte(b + n) = 0
    SysExePath = Utf16Of(b)
    MemFree b
    ' the file was deleted or replaced while the program runs
    If Right$(SysExePath, 10) = " (deleted)" Then SysExePath = Left$(SysExePath, Len(SysExePath) - 10)
End Function

Public Function SysProcessId() As Long
    SysProcessId = getpid()
End Function

' Where the program is in memory: its header, which its table of parts (AT_PHDR) follows.
Public Function SysInstance() As LongLong
    Dim s As String
    If ServeInstance <> 0 Then s = SysLibraryAt(ServeInstance, SysInstance)
    If SysInstance = 0 Then SysInstance = getauxval(3) - 64
End Function

' Marks this program as running, under Name, until it ends. True when another one of the user's had the mark already. The mark is
' a lock on a file in the user's own folder; the system drops it when a program ends in any way. The first one tries for the
' lock alone, then every one shares it, so a third still sees the second when the first has ended.
Public Function SysMarkInstance(ByVal Name As String) As Boolean
    Dim folder As String, at As LongLong, e As String, b As LongLong, n As LongLong, fd As Long, rc As Long, st(0 To 17) As LongLong
    Do
        e = SysEnvNext(at)
        If e = "" Then Exit Do
        If Left$(e, 16) = "XDG_RUNTIME_DIR=" Then folder = Mid$(e, 17): Exit Do
    Loop
    If folder = "" Then
        folder = "/tmp/ube-" & getuid()
        b = Utf8Of(folder, n)
        rc = CMkdir(b, 448)                        ' 0700
        rc = CStat(b, VarPtr(st(0)))
        MemFree b
        ' only a real folder of the user's own (st_mode and st_uid)
        If rc <> 0 Then Exit Function
        If (MemLong(VarPtr(st(3))) And 61440) <> 16384 Or MemLong(VarPtr(st(3)) + 4) <> getuid() Then Exit Function
    End If
    b = Utf8Of(folder & "/" & Name, n)
    fd = COpen(b, &H80042, 384)                    ' O_CLOEXEC, O_CREAT, O_RDWR; 0600
    MemFree b
    If fd < 0 Then Exit Function
    If flock(fd, 6) <> 0 Then SysMarkInstance = True       ' LOCK_EX, LOCK_NB
    rc = flock(fd, 1)                              ' LOCK_SH
End Function

' An entry in the system's log: Kind 1 an error, 2 a warning, 4 information.
Public Sub SysLogEntry(ByVal Kind As Long, ByVal Who As String, ByVal Text As String)
    Dim b As LongLong, f As LongLong, n As LongLong, w As LongLong, level As Long
    w = Utf8Of(Who, n)
    If AtomicCompareExchange(LogName, w, 0) = 0 Then openlog w, 1, 8 Else MemFree w      ' LOG_PID, LOG_USER
    level = 6
    If Kind = 1 Then level = 3
    If Kind = 2 Then level = 4
    b = Utf8Of(Text, n)
    f = Utf8Of("%s", n)
    syslog level, f, b
    MemFree f
    MemFree b
End Sub

' ---------------------------------------------------------------- the environment

' The entries NAME=value that the program was started with, one with each call: At starts as 0. "" after the last one.
Public Function SysEnvNext(ByRef At As LongLong) As String
    Dim p As LongLong
    If At = 0 Then At = SysEnvFirst()
    If At = 0 Or At >= SysEnvEnd() Then Exit Function
    p = At
    SysEnvNext = Utf16Of(p)
    Do While MemByte(At) <> 0
        At = At + 1
    Loop
    At = At + 1
End Function

' Small letters and capitals make different names.
Public Function SysEnvCased() As Boolean
    SysEnvCased = True
End Function

' ---------------------------------------------------------------- programs

' Starts the program of a command line: 0 and its process id, or VB6's error number. The line is read as Windows reads it, so the
' same text means the same on both. Other programs' windows cannot be told how to look: Style does nothing.
Public Function SysShell(ByVal CommandLine As String, ByVal Style As Long, ByRef Id As LongLong) As Long
    Dim prog As String, args() As String, n As LongLong, k As LongLong, bytes As LongLong, argv As LongLong, pid As Long, rc As Long, f As LongLong, _
        node As LongLong, isPath As Boolean, env As LongLong
    SysReap
    n = SplitLine(CommandLine, args)
    If n = 0 Then SysShell = 5: Exit Function
    prog = args(0)
    If prog = "" Then SysShell = 5: Exit Function
    isPath = (InStr(1, prog, "/") > 0 Or InStr(1, prog, "\") > 0)
    If isPath Then prog = SysFullPath(prog)
    If prog = "" Then SysShell = 76: Exit Function
    node = MemAlloc(16)
    argv = MemAlloc(n * 8 + 8)
    For k = 0 To n - 1
        MemLongLong(argv + k * 8) = Utf8Of(args(k), bytes)
    Next
    f = Utf8Of(prog, bytes)
    k = Utf8Of("environ", bytes)
    env = dlsym(0, k)
    MemFree k
    If env <> 0 Then env = MemLongLong(env)
    rc = posix_spawnp(VarPtr(pid), f, 0, 0, argv, env)
    For k = 0 To n - 1
        MemFree MemLongLong(argv + k * 8)
    Next
    MemFree argv
    MemFree f
    Select Case rc
    Case 0
        Id = pid
        MemLongLong(node) = pid
        SysLockEnter KidLock
        MemLongLong(node + 8) = Kids
        Kids = node
        SysLockLeave KidLock
        Exit Function
    Case 2                                         ' ENOENT
        SysShell = 53
        If isPath Then
            If Not IsThere(Left$(prog, InStrRev(prog, "/"))) Then SysShell = 76
        End If
    Case 20: SysShell = 76                         ' ENOTDIR
    Case 12: SysShell = 7                          ' ENOMEM
    Case Else: SysShell = 5
    End Select
    MemFree node
End Function

Private Function IsThere(ByVal Path As String) As Boolean
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Path, n)
    IsThere = (access(b, 0) = 0)
    MemFree b
End Function

' The pieces of a command line, and how many. The first is the program: in quotes, or up to a blank; for a path without quotes that
' has blanks in it the first piece that is a file, as Windows looks for it. The rest by the rules of Windows' C library: 2n
' backslashes before a " are n of them, one more makes it an ordinary character; two " inside quotes are one.
Private Function SplitLine(ByVal S As String, ByRef Args() As String) As LongLong
    Dim i As LongLong, n As LongLong, c As String, j As LongLong, slashes As LongLong, inside As Boolean, piece As String, count As LongLong
    ReDim Args(0 To 7)
    Do While IsBlank(S, 1)
        S = Mid$(S, 2)
    Loop
    n = Len(S)
    If n = 0 Then Exit Function
    If Left$(S, 1) = """" Then
        j = InStr(2, S, """")
        If j = 0 Then j = n + 1
        Args(0) = Mid$(S, 2, j - 2)
        i = j + 1
    Else
        j = NextBlank(S, 1)
        i = j
        Args(0) = Left$(S, j - 1)
        If InStr(1, S, "/") > 0 Or InStr(1, S, "\") > 0 Then
            Do
                If IsFile(Left$(S, j - 1)) Then Args(0) = Left$(S, j - 1): i = j: Exit Do
                If j > n Then Exit Do
                j = NextBlank(S, j + 1)
            Loop
        End If
    End If
    count = 1
    Do
        Do While i <= n
            If Not IsBlank(S, i) Then Exit Do
            i = i + 1
        Loop
        If i > n Then Exit Do
        piece = ""
        inside = False
        Do While i <= n
            c = Mid$(S, i, 1)
            If IsBlank(S, i) And Not inside Then Exit Do
            If c = "\" Then
                slashes = 0
                Do While Mid$(S, i, 1) = "\"
                    slashes = slashes + 1
                    i = i + 1
                Loop
                If Mid$(S, i, 1) = """" Then
                    piece = piece & String$(slashes \ 2, "\")
                    If slashes Mod 2 = 1 Then piece = piece & """": i = i + 1
                Else
                    piece = piece & String$(slashes, "\")
                End If
            ElseIf c = """" Then
                If inside And Mid$(S, i + 1, 1) = """" Then
                    piece = piece & """"
                    i = i + 1
                Else
                    inside = Not inside
                End If
                i = i + 1
            Else
                piece = piece & c
                i = i + 1
            End If
        Loop
        If count > UBound(Args) Then ReDim Preserve Args(0 To count * 2)
        Args(count) = piece
        count = count + 1
    Loop
    SplitLine = count
End Function

Private Function IsBlank(ByRef S As String, ByVal At As LongLong) As Boolean
    IsBlank = (Mid$(S, At, 1) = " " Or Mid$(S, At, 1) = vbTab)
End Function

' The first blank from At on, or the place after the end.
Private Function NextBlank(ByRef S As String, ByVal At As LongLong) As LongLong
    NextBlank = At
    Do While NextBlank <= Len(S)
        If IsBlank(S, NextBlank) Then Exit Function
        NextBlank = NextBlank + 1
    Loop
End Function

Private Function IsFile(ByVal Path As String) As Boolean
    If InStr(1, Path, "/") = 0 And InStr(1, Path, "\") = 0 Then Exit Function
    Path = SysFullPath(Path)
    If Path = "" Then Exit Function
    If Right$(Path, 1) = "/" Then Exit Function
    If IsThere(Path) Then IsFile = Not IsThere(Path & "/.")
End Function

' Programs that have ended stay in the system's list until the one that started them has asked how they ended.
Private Sub SysReap()
    Dim node As LongLong, before As LongLong, nx As LongLong
    SysLockEnter KidLock
    node = Kids
    Do While node <> 0
        nx = MemLongLong(node + 8)
        If waitpid(MemLongLong(node), 0, 1) <> 0 Then          ' WNOHANG: 0 while it runs
            If before = 0 Then Kids = nx Else MemLongLong(before + 8) = nx
            SysFree node
        Else
            before = node
        End If
        node = nx
    Loop
    SysLockLeave KidLock
End Sub

' The bell of the terminal, when there is one.
Public Sub SysBeep()
    Dim b As Long, n As LongLong
    b = 7
    If isatty(2) <> 0 Then n = CWrite(2, VarPtr(b), 1)
End Sub

' Handles the messages that wait for this thread, and lets other programs run.
Public Sub SysDoEvents()
    Dim rc As Long
    SysReap
    If WatchFd <> 0 Then ObjDefault WatchProc, 0, 0
    If MessagesProc <> 0 Then ObjDefault MessagesProc, 0, 0
    If PartnersProc <> 0 Then ObjDefault PartnersProc, 0, 0
    rc = sched_yield()
End Sub

' Input methods have no common way to tell their state here.
Public Function SysIme() As Long
End Function

' ---------------------------------------------------------------- settings
' One UTF-8 text file for each program, $XDG_CONFIG_HOME/vb-program-settings/App.ini: lines [Section], then Key=Value, in the order
' they were first saved. "\" stands before "\", "=", "[" and "]"; \n, \r and \t are a line end, a return and a tab, and \uXXXX is any
' other character that text files cannot hold. Names are the same in small letters and capitals.

Private Function SettingsFolder(ByVal Make As Boolean) As String
    Dim h As String, b As LongLong, n As LongLong, rc As Long
    h = SysEnvironment("XDG_CONFIG_HOME")
    If Left$(h, 1) <> "/" Then
        h = SysEnvironment("HOME")
        If Left$(h, 1) <> "/" Then Exit Function
        h = h & "/.config"
    End If
    SettingsFolder = h & "/vb-program-settings"
    If Make Then
        b = Utf8Of(h, n)
        rc = CMkdir(b, 448)                        ' for the user only (they may be there already)
        MemFree b
        b = Utf8Of(SettingsFolder, n)
        rc = CMkdir(b, 448)
        MemFree b
    End If
End Function

' The program's file, by the name it has in the folder.
Private Function SettingsFile(ByVal Folder As String, ByVal App As String) As String
    If Folder = "" Then Exit Function
    App = Replace(App, "%", "%25")
    App = Replace(App, "/", "%2F")
    App = Replace(App, "\", "%5C")
    App = Replace(App, Chr$(0), "%00")
    SettingsFile = SysFullPath(Folder & "/" & App & ".ini")
End Function

' Holds other programs and threads off the settings until LockEnd; -1 when that cannot be done.
Private Function LockStart(ByVal Folder As String) As Long
    Dim b As LongLong, n As LongLong, rc As Long
    b = Utf8Of(Folder, n)
    LockStart = COpen(b, O_FOLDER, 0)
    MemFree b
    If LockStart < 0 Then Exit Function
    Do
        rc = flock(LockStart, 2)
    Loop While rc <> 0 And SysLastError() = 4      ' EINTR
End Function

Private Sub LockEnd(ByVal Fd As Long)
    Dim rc As Long
    If Fd >= 0 Then rc = CClose(Fd)
End Sub

' The lines of the file; False when it is not there or cannot be read.
Private Function ReadLines(ByVal Path As String, ByRef Lines() As String) As Boolean
    Dim h As LongLong, dev As Boolean, size As LongLong, buf As LongLong, done As LongLong, e As Long
    If Path = "" Then Exit Function
    If SysFileOpen(Path, 1, 0, False, h, dev) <> 0 Then Exit Function
    e = SysFileSize(h, size)
    If e = 0 Then
        buf = MemAlloc(size + 1)
        e = SysFileRead(h, 0, buf, size, done)
        If e = 0 Then Lines = Split(Utf16Of(buf), vbLf)
        MemFree buf
    End If
    ReadLines = (e = 0)
    e = SysFileClose(h)
End Function

' Puts the lines into a new file that takes the old one's place, so that nobody ever finds half of it.
Private Function WriteLines(ByVal Path As String, ByRef Lines() As String) As Boolean
    Dim h As LongLong, dev As Boolean, buf As LongLong, n As LongLong, done As LongLong, e As Long, t As String, b As LongLong
    t = Path & ".new"
    e = SysFileDelete(t)
    If SysFileOpen(t, 2, 0, True, h, dev) <> 0 Then Exit Function
    buf = Utf8Of(Join(Lines, vbLf), n)
    e = SysFileWrite(h, 0, buf, n, done)
    If SysFileClose(h) <> 0 And e = 0 Then e = 5
    MemFree buf
    If e = 0 Then
        buf = Utf8Of(t, n)
        b = Utf8Of(Path, n)
        WriteLines = (CRename(buf, b) = 0)
        MemFree buf
        MemFree b
    End If
    If Not WriteLines Then e = SysFileDelete(t)
End Function

Private Function Escaped(ByVal S As String) As String
    Dim i As LongLong, u As Long, v As Long, plain As Boolean
    For i = 1 To Len(S)
        u = AscW(Mid$(S, i, 1)) And &HFFFF&
        Select Case u
        Case 92, 61, 91, 93: Escaped = Escaped & "\" & ChrW$(u)
        Case 10: Escaped = Escaped & "\n"
        Case 13: Escaped = Escaped & "\r"
        Case 9: Escaped = Escaped & "\t"
        Case &HD800& To &HDFFF&
            ' the two halves of one character stay, half a one does not
            plain = False
            If u < &HDC00& And i < Len(S) Then
                v = AscW(Mid$(S, i + 1, 1)) And &HFFFF&
                plain = (v >= &HDC00& And v <= &HDFFF&)
            End If
            If plain Then
                Escaped = Escaped & Mid$(S, i, 2)
                i = i + 1
            Else
                Escaped = Escaped & "\u" & Right$("000" & Hex$(u), 4)
            End If
        Case 0 To 31: Escaped = Escaped & "\u" & Right$("000" & Hex$(u), 4)
        Case Else: Escaped = Escaped & ChrW$(u)
        End Select
    Next
End Function

Private Function Unescaped(ByVal S As String) As String
    Dim i As LongLong, c As String
    If InStr(1, S, "\") = 0 Then Unescaped = S: Exit Function
    i = 1
    Do While i <= Len(S)
        c = Mid$(S, i, 1)
        If c = "\" Then
            i = i + 1
            c = Mid$(S, i, 1)
            Select Case c
            Case "n": c = vbLf
            Case "r": c = vbCr
            Case "t": c = vbTab
            Case "u"
                If Mid$(S, i + 1, 4) Like "[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" Then
                    c = ChrW$(CLng("&H" & Mid$(S, i + 1, 4)) And &HFFFF&)
                    i = i + 4
                End If
            End Select
        End If
        Unescaped = Unescaped & c
        i = i + 1
    Loop
End Function

' The place of the "=" after a line's name, 0 when the line is no setting.
Private Function NameEnd(ByRef S As String) As LongLong
    Dim i As LongLong
    i = 1
    Do While i <= Len(S)
        Select Case Mid$(S, i, 1)
        Case "\": i = i + 1
        Case "=": NameEnd = i: Exit Function
        Case "[": If i = 1 Then Exit Function
        End Select
        i = i + 1
    Loop
End Function

' The line is [Section]; Under: or [Section\...], as a section of the registry holds those too.
Private Function IsSection(ByRef S As String, ByVal Section As String, ByVal Under As Boolean) As Boolean
    Dim n As String
    If Left$(S, 1) <> "[" Or Right$(S, 1) <> "]" Then Exit Function
    n = UCase$(Unescaped(Mid$(S, 2, Len(S) - 2)))
    Section = UCase$(Section)
    IsSection = (n = Section)
    If Under And Not IsSection Then IsSection = (Left$(n, Len(Section) + 1) = Section & "\")
End Function

' Where a setting's line is. First is its section's line and Last the last line of the section that is not blank; both -1 without it.
Private Function FindKey(ByRef Lines() As String, ByVal Section As String, ByVal Key As String, ByRef First As LongLong, _
    ByRef Last As LongLong) As LongLong
    Dim i As LongLong, e As LongLong
    First = -1
    Last = -1
    FindKey = -1
    Key = UCase$(Key)
    For i = 0 To UBound(Lines)
        If Left$(Lines(i), 1) = "[" Then
            If First >= 0 Then Exit Function
            If IsSection(Lines(i), Section, False) Then First = i: Last = i
        ElseIf First >= 0 Then
            If Lines(i) <> "" Then Last = i
            e = NameEnd(Lines(i))
            If e > 0 And FindKey < 0 Then
                If UCase$(Unescaped(Left$(Lines(i), e - 1))) = Key Then FindKey = i
            End If
        End If
    Next
End Function

' The text of a setting: 0, or 1 when there is none.
Public Function SysSettingGet(App As String, Section As String, Key As String, ByRef Value As String) As Long
    Dim t() As String, a As LongLong, b As LongLong, k As LongLong
    SysSettingGet = 1
    If Not ReadLines(SettingsFile(SettingsFolder(False), App), t) Then Exit Function
    k = FindKey(t, Section, Key, a, b)
    If k < 0 Then Exit Function
    Value = Unescaped(Mid$(t(k), NameEnd(t(k)) + 1))
    SysSettingGet = 0
End Function

Public Function SysSettingSave(App As String, Section As String, Key As String, Value As String) As Boolean
    Dim folder As String, fd As Long, path As String, t() As String, a As LongLong, b As LongLong, k As LongLong, i As LongLong, entry As String, _
        number As Long
    folder = SettingsFolder(True)
    If folder = "" Then Exit Function
    fd = LockStart(folder)
    If fd < 0 Then Exit Function
    On Error GoTo Failed
    path = SettingsFile(folder, App)
    If Not ReadLines(path, t) Then
        If IsThere(path) Then LockEnd fd: Exit Function        ' it is there and cannot be read: it stays as it is
        ReDim t(0 To 0)
    End If
    entry = Escaped(Value)
    k = FindKey(t, Section, Key, a, b)
    If k >= 0 Then
        t(k) = Left$(t(k), NameEnd(t(k))) & entry
    Else
        entry = Escaped(Key) & "=" & entry
        If a < 0 Then entry = "[" & Escaped(Section) & "]" & vbLf & entry: b = LastFull(t)
        ' a new line after line b
        ReDim Preserve t(0 To UBound(t) + 1)
        For i = UBound(t) To b + 2 Step -1
            t(i) = t(i - 1)
        Next
        t(b + 1) = entry
        If b + 1 = UBound(t) Then t(b + 1) = entry & vbLf
    End If
    SysSettingSave = WriteLines(path, t)
    LockEnd fd
    Exit Function
Failed:
    number = Err.Number
    LockEnd fd
    RaiseNumber number
End Function

' The last line that is not blank, -1 when there is none.
Private Function LastFull(ByRef Lines() As String) As LongLong
    LastFull = UBound(Lines)
    Do While LastFull >= 0
        If Lines(LastFull) <> "" Then Exit Function
        LastFull = LastFull - 1
    Loop
End Function

' Deletes a setting, or a section (Key ""), or all the program's (Section "" too). False when it was not there.
Public Function SysSettingDelete(App As String, Section As String, Key As String) As Boolean
    Dim folder As String, fd As Long, path As String, t() As String, a As LongLong, b As LongLong, k As LongLong, i As LongLong, n As LongLong, _
        drop As Boolean, number As Long
    folder = SettingsFolder(False)
    If folder = "" Then Exit Function
    fd = LockStart(folder)
    If fd < 0 Then Exit Function
    On Error GoTo Failed
    path = SettingsFile(folder, App)
    If Section = "" Then
        If path <> "" Then SysSettingDelete = (SysFileDelete(path) = 0)
    ElseIf ReadLines(path, t) Then
        If Key <> "" Then k = FindKey(t, Section, Key, a, b)
        For i = 0 To UBound(t)
            If Key <> "" Then
                drop = (i = k)
            ElseIf Left$(t(i), 1) = "[" Then
                drop = IsSection(t(i), Section, True)
            End If
            If drop Then SysSettingDelete = True Else t(n) = t(i): n = n + 1
        Next
        If SysSettingDelete Then
            If n = 0 Then ReDim t(0 To 0) Else ReDim Preserve t(0 To n - 1)
            SysSettingDelete = WriteLines(path, t)
        End If
    End If
    LockEnd fd
    Exit Function
Failed:
    number = Err.Number
    LockEnd fd
    RaiseNumber number
End Function

' The names (column 0) and texts (column 1) of a section's settings; Count is 0 when there are none.
Public Function SysSettingAll(App As String, Section As String, ByRef All() As String, ByRef Count As LongLong) As Boolean
    Dim t() As String, a As LongLong, b As LongLong, i As LongLong, k As LongLong, e As LongLong
    SysSettingAll = True
    Count = 0
    If Not ReadLines(SettingsFile(SettingsFolder(False), App), t) Then Exit Function
    i = FindKey(t, Section, "", a, b)
    If a < 0 Then Exit Function
    For i = a + 1 To b
        If NameEnd(t(i)) > 0 Then Count = Count + 1
    Next
    If Count = 0 Then Exit Function
    ReDim All(0 To Count - 1, 0 To 1)
    For i = a + 1 To b
        e = NameEnd(t(i))
        If e > 0 Then
            All(k, 0) = Unescaped(Left$(t(i), e - 1))
            All(k, 1) = Unescaped(Mid$(t(i), e + 1))
            k = k + 1
        End If
    Next
End Function
