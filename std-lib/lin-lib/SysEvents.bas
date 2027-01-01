Attribute VB_Name = "SysEvents"
' What Linux tells the SysInfo objects of a thread: the kernel's own notices are here, those of the session (logind) in SysSession, those of the
' X server in XNotices. All descriptors of a thread are in one epoll descriptor (SysProc.WatchFd), which DoEvents and the waiting for messages look
' at. What a system does not have never comes. win-lib has a module with the same procedures.
Option Explicit

Private Declare Function epoll_create1 Lib "libc.so.6" (ByVal Flags As Long) As Long
Private Declare Function epoll_ctl Lib "libc.so.6" (ByVal Ep As Long, ByVal Op As Long, ByVal Fd As Long, ByVal Ev As LongPtr) As Long
Private Declare Function epoll_wait Lib "libc.so.6" (ByVal Ep As Long, ByVal Evs As LongPtr, ByVal Count As Long, ByVal Timeout As Long) As Long
Private Declare Function eventfd Lib "libc.so.6" (ByVal Start As Long, ByVal Flags As Long) As Long
Private Declare Function timerfd_create Lib "libc.so.6" (ByVal Clock As Long, ByVal Flags As Long) As Long
Private Declare Function timerfd_settime Lib "libc.so.6" (ByVal Fd As Long, ByVal Flags As Long, ByVal NewValue As LongPtr, ByVal OldValue As LongPtr) As Long
Private Declare Function inotify_init1 Lib "libc.so.6" (ByVal Flags As Long) As Long
Private Declare Function inotify_add_watch Lib "libc.so.6" (ByVal Fd As Long, ByVal Path As LongPtr, ByVal Mask As Long) As Long
Private Declare Function socket Lib "libc.so.6" (ByVal Family As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function bind Lib "libc.so.6" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Size As Long) As Long
Private Declare Function recvfrom Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Flags As Long, _
    ByVal From As LongPtr, ByVal FromSize As LongPtr) As LongPtr
Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function CWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function access Lib "libc.so.6" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function uname Lib "libc.so.6" (ByVal Buffer As LongPtr) As Long
Private Declare Function sigaction Lib "libc.so.6" (ByVal Number As Long, ByVal NewAction As LongPtr, ByVal OldAction As LongPtr) As Long

Private Const TEXT_BYTES As Long = 16384            ' the longest notice of the kernel or udev, with room
Private PerThread mWatch As SysWatch                ' every descriptor of this thread is closed by it
Private PerThread mWake As Long
Private PerThread mTime As Long
Private PerThread mDevices As Long
Private PerThread mPower(0 To 4) As Long            ' the last values
Private PerThread mDrives() As String               ' the drives that are mounted
Private PerThread mKinds() As Long
Private PerThread mRouteFd As Long
Private PerThread mRouteTimer As Long
Private PerThread mRoutes As String
Private PerThread mFonts As Long
Private PerThread mFontTimer As Long
Private PerThread mFontFolders As Long              ' how many there are
Private PerThread mFontsMoved As Boolean            ' in one of them, not only in a folder where one may come
Private PerThread mParents As String                ' the numbers of those, a blank around each
Private PerThread mThemeClock As Long
Private PerThread mShortAt As LongLong              ' when the memory was short last, 0 before the first look

' SIGHUP and SIGTERM (CatchEnd): every thread with a SysInfo is asked, the last one that answers ends the program
Private Const END_THREADS As Long = 32
Private mEndLock As LongLong
Private mEndWakes As LongLong                       ' the eventfds of those threads, each + 1; 0: a free place
Private mEndSignal As Long                          ' the signal, until all have answered
Private mEndTurn As Long                            ' counts the signals
Private mEndBusy As Long                            ' how many are in the event now
Private mEndAsked As Long                           ' how many threads have not answered yet
Private mEndStays As Long                           ' 1: one of them said Cancel
Private PerThread mEndSeen As Long                  ' the last mEndTurn that this thread answered

' (each thread has its own table of windows)
Public Function SysWindowElsewhere(ByVal hWnd As LongLong) As Boolean
End Function

' ---------------------------------------------------------------- the watching

' Begins to watch for this thread. Gives what WatchWake needs, 0 when that is not possible.
Public Function WatchStart() As LongLong
    Dim ep As Long
    ep = epoll_create1(&H80000)                     ' EPOLL_CLOEXEC
    If ep < 0 Then Exit Function
    mWake = eventfd(0, &H80800)                     ' EFD_CLOEXEC, EFD_NONBLOCK
    If mWake < 0 Then CClose ep: Exit Function
    Set mWatch = New SysWatch
    mWatch.Wake = mWake + 1
    WatchStart = mWake + 1
    mWatch.AtEnd AddressOf DropWatch, ep
    WatchFd = ep + 1
    WatchProc = AddressOf Serve
    mThemeClock = 0
    Watching mWake, AddressOf Woken
    If [@Handled]("SysInfo", "TimeChanged") Then WatchTime
    If [@Handled]("SysInfo", "DeviceArrival") Then
        WatchDevices
    ElseIf [@Handled]("SysInfo", "DeviceRemoveComplete") Then
        WatchDevices
    ElseIf [@Handled]("SysInfo", "DeviceOtherEvent") Then
        WatchDevices
    ElseIf [@Handled]("SysInfo", "PowerStatusChanged") Then
        WatchDevices
    End If
    If [@Handled]("SysInfo", "DeviceArrival") Then
        WatchDrives
    ElseIf [@Handled]("SysInfo", "DeviceRemoveComplete") Then
        WatchDrives
    End If
    If [@Handled]("SysInfo", "NetworkChanged") Then WatchRoutes
    If [@Handled]("SysInfo", "FontsChanged") Then WatchFonts
    If [@Handled]("SysInfo", "LowMemory") Then WatchMemory
    If [@Handled]("SysInfo", "SessionEnding") Then CatchEnd
    SysSession.SessionStart
    XNotices.NoticesStart
End Function

Public Function HotKeyAdd(ByVal Key As Long) As Boolean
    If WatchFd <> 0 Then HotKeyAdd = XNotices.HotKeyAdd(Key)
End Function

Public Sub HotKeyDrop(ByVal Key As Long)
    XNotices.HotKeyDrop Key
End Sub

Public Sub WatchStop()
    Set mWatch = Nothing
End Sub

' From any thread: the thread with that eventfd looks whether it still has objects.
Public Sub WatchWake(ByVal Wake As LongLong)
    Dim one As LongLong
    one = 1
    CWrite Wake - 1, VarPtr(one), 8
End Sub

' Proc (a Function that gives 0) is called when there is something to read from Fd, until it has read it; OnlyNew: once for each new notice.
' Fd is closed at the end.
Public Sub Watching(ByVal Fd As Long, ByVal Proc As LongLong, Optional ByVal OnlyNew As Boolean)
    Dim e(0 To 2) As Long
    e(0) = 1                                        ' EPOLLIN
    If OnlyNew Then e(0) = &H80000001               ' EPOLLET
    MemLongLong(VarPtr(e(1))) = Proc
    epoll_ctl WatchFd - 1, 1, Fd, VarPtr(e(0))
    mWatch.AtEnd AddressOf DropFd, Fd
End Sub

' Fd is closed now.
Public Sub Unwatch(ByVal Fd As Long)
    mWatch.EndNow AddressOf DropFd, Fd
End Sub

' Something else that ends with the watching.
Public Sub WatchEnds(ByVal Proc As LongLong, ByVal What As LongLong)
    mWatch.AtEnd Proc, What
End Sub

Private Function DropFd(ByVal Block As LongLong, ByVal Fd As LongLong, ByVal B As LongLong) As Long
    CClose Fd
End Function

Private Function DropWatch(ByVal Block As LongLong, ByVal Fd As LongLong, ByVal B As LongLong) As Long
    WatchFd = 0
    CClose Fd
End Function

' What has something to read is served, one after the other (so many at most: the program has other work). An event may end the watching.
Private Function Serve(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim e(0 To 2) As Long, i As Long
    For i = 1 To 100
        If WatchFd = 0 Then Exit Function
        If epoll_wait(WatchFd - 1, VarPtr(e(0)), 1, 0) <= 0 Then Exit Function
        ObjDefault MemLongLong(VarPtr(e(1))), 0, 0
    Next
End Function

Private Function Woken(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    FdRead mWake
    If [@Handled]("SysInfo", "SessionEnding") Then AnswerEnd
    StopIfIdle
End Function

' Takes the number out of an eventfd or a timer.
Public Sub FdRead(ByVal Fd As Long)
    Dim n As LongLong
    CRead Fd, VarPtr(n), 8
End Sub

' A clock that calls Proc once when RingIn's time is over; Proc must read it (FdRead).
Public Function NewClock(ByVal Proc As LongLong) As Long
    NewClock = timerfd_create(1, &H80800)           ' CLOCK_MONOTONIC, TFD_CLOEXEC, TFD_NONBLOCK
    If NewClock >= 0 Then Watching NewClock, Proc
End Function

Public Sub RingIn(ByVal Clock As Long, ByVal Milliseconds As Long)
    Dim t(0 To 3) As LongLong
    t(2) = Milliseconds \ 1000: t(3) = (Milliseconds Mod 1000) * 1000000
    timerfd_settime Clock, 0, VarPtr(t(0)), 0
End Sub

' ---------------------------------------------------------------- the clock is set

Private Sub WatchTime()
    mTime = timerfd_create(0, &H80800)              ' CLOCK_REALTIME
    If mTime < 0 Then Exit Sub
    SetTime
    Watching mTime, AddressOf TimeSet
End Sub

' A time far away, which setting the clock cancels.
Private Sub SetTime()
    Dim t(0 To 3) As LongLong
    t(2) = 253402300799^                            ' the end of the year 9999
    timerfd_settime mTime, 3, VarPtr(t(0)), 0       ' TFD_TIMER_ABSTIME, TFD_TIMER_CANCEL_ON_SET
End Sub

Private Function TimeSet(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    FdRead mTime
    SetTime
    Announce TellTime
End Function

' ---------------------------------------------------------------- the kernel's sockets

' A netlink socket that hears the Groups of Protocol, or -1.
Private Function OpenNetlink(ByVal Protocol As Long, ByVal Groups As Long) As Long
    Dim a(0 To 2) As Long
    OpenNetlink = socket(16, &H80803, Protocol)     ' AF_NETLINK, SOCK_RAW, SOCK_CLOEXEC, SOCK_NONBLOCK
    If OpenNetlink < 0 Then Exit Function
    a(0) = 16: a(2) = Groups
    If bind(OpenNetlink, VarPtr(a(0)), 12) <> 0 Then CClose OpenNetlink: OpenNetlink = -1
End Function

' The next notice; gives how many bytes, 0 for none. Only the kernel and the superuser can write to a group: what comes to this socket alone
' is another program's and does not count.
Private Function ReadNetlink(ByVal Fd As Long, ByVal Buffer As LongLong) As Long
    Dim from(0 To 2) As Long, size As Long
    size = 12
    ReadNetlink = recvfrom(Fd, Buffer, TEXT_BYTES - 1, 0, VarPtr(from(0)), VarPtr(size))
    If ReadNetlink < 0 Or from(2) = 0 Then ReadNetlink = 0
End Function

' ---------------------------------------------------------------- devices

' udev tells of a device when its file is ready and the user may use it; without udev the kernel's own notices are taken.
Private Sub WatchDevices()
    Dim s As String, b As LongLong, n As LongLong, group As Long
    s = "/run/udev/control"
    b = Utf8Of(s, n)
    group = IIf(access(b, 0) = 0, 2, 1)
    MemFree b
    mDevices = OpenNetlink(15, group)               ' NETLINK_KOBJECT_UEVENT
    If mDevices < 0 Then Exit Sub
    PowerValues mPower
    Watching mDevices, AddressOf DeviceTold
End Sub

' One notice: texts KEY=VALUE with a zero after each. udev puts a header before them, the kernel ACTION@PATH.
Private Function DeviceTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim buf() As Byte, p As LongLong, n As Long, last As LongLong, first As LongLong, s As String, i As Long, k As Long
    Dim action As String, system As String, name As String, card As String
    ReDim buf(0 To TEXT_BYTES)
    p = VarPtr(buf(0))
    n = ReadNetlink(mDevices, p)
    If n = 0 Then Exit Function
    last = p + n
    first = p
    If Utf16Of(p) = "libudev" Then
        If n < 40 Then Exit Function
        i = MemLong(p + 16)
        If i < 0 Or i > n Then Exit Function
        first = p + i
    End If
    p = first
    Do While p < last
        s = Utf16Of(p)
        i = InStr(s, "=")
        If i > 0 Then
            Select Case Left$(s, i - 1)
            Case "ACTION": action = Mid$(s, i + 1)
            Case "SUBSYSTEM": system = Mid$(s, i + 1)
            Case "DEVNAME": name = Mid$(s, i + 1): If Left$(name, 1) <> "/" Then name = "/dev/" & name
            Case "INTERFACE": card = Mid$(s, i + 1)
            End Select
        End If
        Do While MemByte(p) <> 0
            p = p + 1
        Loop
        p = p + 1
    Loop
    If system = "power_supply" Then
        If [@Handled]("SysInfo", "PowerStatusChanged") Then PowerTold
    End If
    If system = "net" And name = "" Then name = card
    k = IIf(system = "tty", 3, 5)
    Select Case action
    Case ""
    Case "add": If name <> "" Then Announce TellDeviceArrival, k, 0, 0, name
    Case "remove": If name <> "" Then Announce TellDeviceRemoveComplete, k, 0, 0, name
    Case Else: Announce TellDeviceOther, k, 0, first, action
    End Select
End Function

' The kernel repeats itself: only new values count.
Private Sub PowerTold()
    Dim v(0 To 4) As Long
    PowerValues v
    If v(0) = mPower(0) And v(1) = mPower(1) And v(2) = mPower(2) Then Exit Sub
    mPower(0) = v(0): mPower(1) = v(1): mPower(2) = v(2)
    Announce TellPowerStatus
End Sub

' ---------------------------------------------------------------- drives

Private Sub WatchDrives()
    Dim s As String, b As LongLong, n As LongLong, fd As Long
    s = "/proc/self/mountinfo"
    b = Utf8Of(s, n)
    fd = COpen(b, &H80000, 0)
    MemFree b
    If fd < 0 Then Exit Sub
    SysDriveList mDrives, mKinds
    ' (there is always something to read in this file)
    Watching fd, AddressOf DrivesTold, True
End Sub

Private Function DrivesTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim was() As String, wasKind() As Long, now() As String, kind() As Long
    was = mDrives: wasKind = mKinds
    SysDriveList now, kind
    mDrives = now: mKinds = kind
    TellNew TellDeviceRemoveComplete, was, wasKind, now
    TellNew TellDeviceArrival, now, kind, was
End Function

' What is in the first list and not in the second. The data are those of Windows: 1 a disk in a drive, 2 on the network.
Private Sub TellNew(ByVal What As SystemNotice, Names() As String, Kinds() As Long, Others() As String)
    Dim i As Long, j As Long
    For i = 0 To UBound(Names)
        For j = 0 To UBound(Others)
            If Names(i) = Others(j) Then Exit For
        Next
        If j > UBound(Others) Then Announce What, 2, 0, IIf(Kinds(i) = 4, 2, IIf(Kinds(i) = 5, 1, 0)), Names(i)
    Next
End Sub

' ---------------------------------------------------------------- the network

Private Sub WatchRoutes()
    mRouteFd = OpenNetlink(0, &H441)                ' NETLINK_ROUTE: RTMGRP_LINK, RTMGRP_IPV4_ROUTE, RTMGRP_IPV6_ROUTE
    If mRouteFd < 0 Then Exit Sub
    mRoutes = RoutesNow()
    mRouteTimer = NewClock(AddressOf RoutesRest)
    Watching mRouteFd, AddressOf RoutesTold
End Sub

Private Function RoutesTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim buf() As Byte
    ReDim buf(0 To TEXT_BYTES)
    recvfrom mRouteFd, VarPtr(buf(0)), TEXT_BYTES, 0, 0, 0
    RingIn mRouteTimer, 300
End Function

' Nothing has changed for a moment.
Private Function RoutesRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim s As String
    FdRead mRouteTimer
    s = RoutesNow()
    If s = mRoutes Then Exit Function
    mRoutes = s
    Announce TellNetwork, -(s <> "")
End Function

' The connections with a way out to other networks: their names, "" for none.
Private Function RoutesNow() As String
    Dim line As Variant, p() As String
    For Each line In Split(TextOfFile("/proc/net/route"), vbLf)
        p = Split(line, vbTab)                       ' the interface, destination, gateway, flags, ..., mask
        If UBound(p) >= 7 Then
            If p(1) = "00000000" And p(7) = "00000000" Then If IsWay(p(3), p(0)) Then RoutesNow = RoutesNow & p(0) & " "
        End If
    Next
    For Each line In Split(TextOfFile("/proc/net/ipv6_route"), vbLf)
        p = Split(Trim$(Replace(line, "  ", " ")), " ")
        If UBound(p) >= 9 Then
            If p(1) = "00" And p(9) <> "lo" And p(0) = String$(32, "0") Then If IsWay(p(8), p(9)) Then RoutesNow = RoutesNow & p(9) & "6 "
        End If
    Next
End Function

' RTF_UP and not RTF_REJECT, and the interface is connected (a fixed address keeps its route when the cable is out).
Private Function IsWay(ByVal Flags As String, ByVal Name As String) As Boolean
    Dim s As String
    If (Val("&H" & Flags & "&") And &H201) <> 1 Then Exit Function
    s = TextOfFile("/sys/class/net/" & Name & "/operstate")
    IsWay = Left$(s, 4) <> "down" And Left$(s, 14) <> "lowerlayerdown"
End Function

' ---------------------------------------------------------------- fonts

Private Sub WatchFonts()
    mFontTimer = NewClock(AddressOf FontsRest)
    ListFonts
End Sub

' Every folder with fonts. The kernel tells of one folder only, so all of them are listed again after each change.
Private Sub ListFonts()
    Dim home As String, data As String
    mFonts = inotify_init1(&H80800)
    If mFonts < 0 Then Exit Sub
    mParents = " ": mFontFolders = 0
    home = SysEnvironment("HOME")
    data = SysEnvironment("XDG_DATA_HOME")
    If Left$(data, 1) <> "/" Then data = home & "/.local/share"
    FontFolder "/usr/share/fonts"
    FontFolder "/usr/local/share/fonts"
    FontFolder data & "/fonts"
    FontFolder home & "/.fonts"
    Watching mFonts, AddressOf FontsTold
End Sub

' A folder with all that are in it, or the nearest one above it that is there.
Private Sub FontFolder(ByVal Path As String)
    Dim i As Long
    If AddFonts(Path, 0) Then Exit Sub
    Do
        i = InStrRev(Path, "/")
        If i < 2 Then Exit Sub
        Path = Left$(Path, i - 1)
        i = AddWatch(Path)
    Loop While i < 0
    If InStr(mParents, " " & i & " ") = 0 Then mParents = mParents & i & " "
End Sub

Private Function AddWatch(ByVal Path As String) As Long
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Path, n)
    AddWatch = inotify_add_watch(mFonts, b, &H10003CA)     ' IN_ONLYDIR; closed after writing, moved, created, deleted
    MemFree b
End Function

Private Function AddFonts(ByVal Path As String, ByVal Depth As Long) As Boolean
    Dim list As LongLong, name As String, a As Long
    If AddWatch(Path) < 0 Then Exit Function
    AddFonts = True
    mFontFolders = mFontFolders + 1
    If Depth > 8 Then Exit Function
    If SysListStart(Path & "/", list) <> 0 Then Exit Function
    Do While SysListNext(list, name, a)
        If (a And 16) <> 0 And name <> "." And name <> ".." Then AddFonts Path & "/" & name, Depth + 1
    Loop
    SysListEnd list
End Function

Private Function FontsTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim buf() As Byte, n As Long, p As LongLong, last As LongLong
    ReDim buf(0 To TEXT_BYTES)
    p = VarPtr(buf(0))
    n = CRead(mFonts, p, TEXT_BYTES)
    last = p + n
    Do While p < last                               ' inotify_event: the folder's number, mask, cookie, the length of the name, the name
        If InStr(mParents, " " & MemLong(p) & " ") = 0 Then mFontsMoved = True
        p = p + 16 + MemLong(p + 12)
    Loop
    RingIn mFontTimer, 500
End Function

' All is written.
Private Function FontsRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim n As Long, moved As Boolean
    FdRead mFontTimer
    n = mFontFolders: moved = mFontsMoved
    mFontsMoved = False
    Unwatch mFonts
    ListFonts
    If moved Or n <> mFontFolders Then Announce TellFonts
End Function

' ---------------------------------------------------------------- the desktop's look

' It changed, as the X server or the portal say: often both, and more than once.
Public Sub ThemeSoon()
    If mThemeClock = 0 Then mThemeClock = NewClock(AddressOf ThemeRest)
    RingIn mThemeClock, 100
End Sub

Private Function ThemeRest(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    FdRead mThemeClock
    Announce TellTheme
End Function

' ---------------------------------------------------------------- memory

' The kernel tells when programs had to wait for memory for 0.15 seconds within 2.
Private Sub WatchMemory()
    Dim s As String, b As LongLong, n As LongLong, fd As Long
    s = "/proc/pressure/memory"
    b = Utf8Of(s, n)
    fd = COpen(b, &H80802, 0)                       ' O_RDWR, O_CLOEXEC, O_NONBLOCK
    MemFree b
    If fd < 0 Then Exit Sub
    s = "some 150000 2000000"
    b = Utf8Of(s, n)
    If CWrite(fd, b, n + 1) < 0 Then
        CClose fd
    Else
        ' (the file itself can always be read)
        Watching fd, AddressOf MemoryTold, True
    End If
    MemFree b
    mShortAt = 0
End Sub

' Once for each time that it is short: half a minute without a notice lies between two.
Private Function MemoryTold(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim was As LongLong
    was = mShortAt
    mShortAt = SysMilliseconds()
    If was = 0 Then mShortAt = 1: Exit Function     ' (the first call only says that there is a file)
    If was = 1 Or mShortAt - was > 30000 Then Announce TellLowMemory
End Function

' ---------------------------------------------------------------- the end

' SIGHUP and SIGTERM become SessionEnding, unless the program ignores them. Forms that catch them too are asked after it (SysLin.EndNext).
Private Sub CatchEnd()
    Dim i As Long, a(0 To 18) As LongLong           ' struct sigaction: the handler, 128 bytes of mask, the flags
    SysLockEnter mEndLock
    If mEndWakes = 0 Then mEndWakes = SysAlloc(END_THREADS * 4)
    For i = 0 To END_THREADS - 1
        If mEndWakes = 0 Then Exit For
        If MemLong(mEndWakes + i * 4) = 0 Then
            MemLong(mEndWakes + i * 4) = mWake + 1
            mWatch.AtEnd AddressOf DropEnd, mEndWakes + i * 4
            Exit For
        End If
    Next
    mEndSeen = mEndTurn
    If EndCatcher = 0 And mEndWakes <> 0 Then
        EndCatcher = AddressOf EndCame
        CatchOne 1
        CatchOne 15
    End If
    SysLockLeave mEndLock
End Sub

Private Sub CatchOne(ByVal Number As Long)
    Dim a(0 To 18) As LongLong
    If sigaction(Number, 0, VarPtr(a(0))) <> 0 Then Exit Sub
    If a(0) = 1 Then Exit Sub                       ' SIG_IGN
    If a(0) <> 0 Then EndNext = a(0)
    a(0) = EndCatcher: a(17) = &H10000000           ' SA_RESTART
    sigaction Number, VarPtr(a(0)), 0
End Sub

Private Function DropEnd(ByVal Block As LongLong, ByVal Place As LongLong, ByVal B As LongLong) As Long
    SysLockEnter mEndLock
    MemLong(Place) = 0
    SysLockLeave mEndLock
    AnswerEnd                                       ' (nobody is left here to say Cancel)
End Function

' The signal, on any thread and at any place in it: nothing here may take a lock or memory. A second one ends the program at once, and so does
' the first when no thread is left that could be asked.
Private Sub EndCame(ByVal Number As Long)
    Dim i As Long, n As Long, one As LongLong, fd As Long, e As Long
    If EndState = 0 Then
        For i = 0 To END_THREADS - 1
            If MemLong(mEndWakes + i * 4) <> 0 Then n = n + 1
        Next
    End If
    If n = 0 Then
        If EndState = 0 And EndNext <> 0 Then CallEnd Number Else SysEndNow Number
        Exit Sub
    End If
    e = SysErrno
    EndState = 1
    mEndSignal = Number: mEndStays = 0: mEndAsked = n
    SysEndIn Number, 2000                           ' (as XEvents.OnSignal)
    mEndTurn = mEndTurn + 1
    one = 1
    For i = 0 To END_THREADS - 1
        fd = MemLong(mEndWakes + i * 4)
        If fd <> 0 Then CWrite fd - 1, VarPtr(one), 8
    Next
    SysErrno = e
End Sub

' This thread's objects are asked, if a signal came since.
Private Sub AnswerEnd()
    Dim cancel As Boolean, number As Long
    If mEndSeen = mEndTurn Then Exit Sub
    mEndSeen = mEndTurn
    number = mEndSignal
    EndState = 2
    If AtomicAdd(mEndBusy, 1) > 0 Then SysEndIn 0, 0
    Announce TellSessionEnding, IIf(number = 1, 1, 2), Cancel:=cancel
    If cancel Then mEndStays = 1
    If AtomicAdd(mEndBusy, -1) = 0 Then SysEndIn number, 2000      ' (for those that have not answered)
    If AtomicAdd(mEndAsked, -1) > 0 Then Exit Sub
    mEndSignal = 0
    SysEndIn 0, 0
    EndState = 0
    If mEndStays = 0 Then EndIsNear number
End Sub

' The program has to end and nobody said Cancel: its forms are asked, or without forms it ends as with End.
Public Sub EndIsNear(ByVal Number As Long)
    If ProjectCarried Then
        If EndNext <> 0 Then CallEnd Number Else If NoneLoaded() Then Runtime.EventEnd 0
    Else
        If EndNext <> 0 Then CallEnd Number Else If NoForms() Then Runtime.EventEnd 0
    End If
End Sub

Private Sub CallEnd(ByVal Number As Long)
    Dim proc As LongLong
    proc = EndNext
    Asm Uses rbx
        mov rax, proc
        mov edi, Number
        mov rbx, rsp
        and rsp, -16
        call rax
        mov rsp, rbx
    End Asm
End Sub

' ---------------------------------------------------------------- what the properties tell

' ACStatus, BatteryStatus, BatteryLifePercent (255: not known), BatteryLifeTime, BatteryFullTime (-1: not known), with Windows' meanings. Several
' batteries count as one.
Public Sub PowerValues(V() As Long)
    Dim list As LongLong, name As String, a As Long, s As String, onMains As Long, full As Double, now As Double, rate As Double, n As Long, percent As Double
    Dim charging As Boolean, empties As Boolean, u As Double
    V(0) = 1: V(1) = 128: V(2) = 255: V(3) = -1: V(4) = -1
    If SysListStart("/sys/class/power_supply/", list) <> 0 Then Exit Sub
    onMains = -1
    Do While SysListNext(list, name, a)
        If Left$(name, 1) <> "." Then
            s = "/sys/class/power_supply/" & name & "/"
            If Said(s & "scope") = "Device" Then
                ' (the battery of a mouse)
            ElseIf Said(s & "type") = "Battery" Then
                If Said(s & "present") <> "0" Then
                    n = n + 1
                    percent = percent + Val(Said(s & "capacity"))
                    Select Case Said(s & "status")
                    Case "Charging": charging = True
                    Case "Discharging": empties = True
                    End Select
                    ' in millionths of a watt and its hours, or of an ampere
                    u = 1
                    If Said(s & "energy_full") = "" Then u = Val(Said(s & "voltage_now")) / 1000000
                    full = full + u * Val(Said(s & "energy_full") & Said(s & "charge_full"))
                    now = now + u * Val(Said(s & "energy_now") & Said(s & "charge_now"))
                    rate = rate + u * Val(Said(s & "power_now") & Said(s & "current_now"))
                End If
            ElseIf Said(s & "online") <> "" Then
                If Said(s & "online") <> "0" Then onMains = 1 Else If onMains < 0 Then onMains = 0
            End If
        End If
    Loop
    SysListEnd list
    If n = 0 Then Exit Sub
    percent = percent / n
    If full > 0 Then percent = now / full * 100
    If percent > 100 Then percent = 100
    V(2) = Int(percent + 0.5)
    V(1) = IIf(V(2) > 66, 1, IIf(V(2) < 5, 4, IIf(V(2) < 33, 2, 0)))
    If charging Then V(1) = V(1) Or 8
    V(0) = IIf(onMains >= 0, onMains, IIf(empties, 0, 1))
    If V(0) = 0 And rate > 0 Then V(3) = now / rate * 3600: V(4) = full / rate * 3600
End Sub

' The first line of a small file, "" when there is none.
Private Function Said(ByVal Path As String) As String
    Said = Replace(TextOfFile(Path), vbLf, "")
End Function

' The kind of system (Windows has 2; 4 is Linux), the kernel's major and minor version and its patch.
Public Sub SystemNumbers(V() As Long)
    Dim b(0 To 97) As Long, p() As String           ' struct utsname: texts of 65 bytes, the third is the release
    uname VarPtr(b(0))
    p = Split(Utf16Of(VarPtr(b(0)) + 130) & "..", ".")
    V(0) = 4: V(1) = Val(p(0)): V(2) = Val(p(1)): V(3) = Val(p(2))
End Sub
