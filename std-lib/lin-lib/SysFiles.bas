Attribute VB_Name = "SysFiles"
' The Linux side of files and folders (vb6-lang/13-files.md), over the C library. Only std-lib sees these names (Internal= in
' LinLib.ube). win-lib has a module with the same procedures. Functions As Long give 0, or the error number that Windows has for
' the same (WinError). Paths are those SysFullPath gave.
'
' Linux has no share modes: every open file of a UBE program holds locks on four marker bytes far beyond any file's end ("reads",
' "writes", "denies reading", "denies writing"), and Open looks at those of the others.
Option Explicit

Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function CWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function pread Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, _
    ByVal Offset As LongLong) As LongPtr
Private Declare Function pwrite Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, _
    ByVal Offset As LongLong) As LongPtr
Private Declare Function ftruncate Lib "libc.so.6" (ByVal Fd As Long, ByVal Length As LongLong) As Long
Private Declare Function fsync Lib "libc.so.6" (ByVal Fd As Long) As Long
Private Declare Function fcntl Lib "libc.so.6" (ByVal Fd As Long, ByVal Cmd As Long, ByVal Arg As LongPtr) As Long
Private Declare Function statx Lib "libc.so.6" (ByVal Dirfd As Long, ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mask As Long, _
    ByVal Buffer As LongPtr) As Long
Private Declare Function chmod Lib "libc.so.6" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function fchmod Lib "libc.so.6" (ByVal Fd As Long, ByVal Mode As Long) As Long
Private Declare Function unlink Lib "libc.so.6" (ByVal Path As LongPtr) As Long
Private Declare Function CRename Lib "libc.so.6" Alias "rename" (ByVal Path As LongPtr, ByVal NewPath As LongPtr) As Long
Private Declare Function renameat2 Lib "libc.so.6" (ByVal Dirfd As Long, ByVal Path As LongPtr, ByVal NewDirfd As Long, _
    ByVal NewPath As LongPtr, ByVal Flags As Long) As Long
Private Declare Function CMkdir Lib "libc.so.6" Alias "mkdir" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function CRmdir Lib "libc.so.6" Alias "rmdir" (ByVal Path As LongPtr) As Long
Private Declare Function CChdir Lib "libc.so.6" Alias "chdir" (ByVal Path As LongPtr) As Long
Private Declare Function getcwd Lib "libc.so.6" (ByVal Buffer As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Function opendir Lib "libc.so.6" (ByVal Path As LongPtr) As LongPtr
Private Declare Function readdir Lib "libc.so.6" (ByVal Dir As LongPtr) As LongPtr
Private Declare Function closedir Lib "libc.so.6" (ByVal Dir As LongPtr) As Long
Private Declare Function futimens Lib "libc.so.6" (ByVal Fd As Long, ByVal Times As LongPtr) As Long
Private Declare Function localtime_r Lib "libc.so.6" (ByVal Timer As LongPtr, ByVal Tm As LongPtr) As LongPtr
Private Declare Function getrlimit Lib "libc.so.6" (ByVal Resource As Long, ByVal Limits As LongPtr) As Long
Private Declare Function setrlimit Lib "libc.so.6" (ByVal Resource As Long, ByVal Limits As LongPtr) As Long

Private Const AT_FDCWD As Long = -100
Private Const O_RDWR As Long = 2
Private Const O_CREAT As Long = 64
Private Const O_EXCL As Long = 128
Private Const O_USUAL As Long = &H80100            ' O_CLOEXEC, O_NOCTTY
Private Const F_OFD_GETLK As Long = 36
Private Const F_OFD_SETLK As Long = 37
Private Const F_RDLCK As Long = 0
Private Const F_WRLCK As Long = 1
Private Const F_UNLCK As Long = 2
Private Const MARKS As LongLong = 9223372036854775792^     ' the first marker byte; the others follow
Private Const ST_MODE As Long = 28                 ' in a struct statx
Private Const ST_INODE As Long = 32
Private Const ST_SIZE As Long = 40
Private Const ST_ATIME As Long = 64
Private Const ST_MTIME As Long = 112
Private Const ST_DEVICE As Long = 136
Private Const ENOENT As Long = 2
Private Const EINTR As Long = 4
Private Const EACCES As Long = 13

Private Type StatBox                               ' a struct statx
    Words(0 To 31) As LongLong
End Type

Private LimitRaised As Boolean                     ' RLIMIT_NOFILE is at its hard limit (every thread would do the same)

' ---------------------------------------------------------------- errors

' The error number of Windows for errno.
Private Function WinError() As Long
    Select Case SysLastError()
    Case ENOENT: WinError = 2
    Case 1, EACCES, 21, 36, 40: WinError = 5       ' EPERM, EACCES, EISDIR, ENAMETOOLONG, ELOOP
    Case 20: WinError = 3                          ' ENOTDIR
    Case 11: WinError = 33                         ' EAGAIN
    Case 16, 26, 30: WinError = 32                 ' EBUSY, ETXTBSY, EROFS
    Case 23, 24: WinError = 4                      ' ENFILE, EMFILE
    Case 27, 28, 122: WinError = 112               ' EFBIG, ENOSPC, EDQUOT
    Case 5: WinError = 30                          ' EIO
    Case 6, 19: WinError = 15                      ' ENXIO, ENODEV
    Case 22: WinError = 123                        ' EINVAL
    Case 17: WinError = 183                        ' EEXIST
    Case 18: WinError = 17                         ' EXDEV
    Case 39: WinError = 145                        ' ENOTEMPTY
    Case Else: WinError = 31
    End Select
End Function

' The same for an action on Path: 3 instead of 2 when its folder is not there either.
Private Function PathError(ByVal Path As String) As Long
    Dim st As StatBox
    PathError = WinError()
    If PathError <> 2 Then Exit Function
    If Not StatOf(FolderOf(Path), st) Then PathError = 3
End Function

' The folder that Path is in, without its last "/" (but "/" itself).
Private Function FolderOf(ByVal Path As String) As String
    Dim i As LongLong
    Do While Len(Path) > 1 And Right$(Path, 1) = "/"
        Path = Left$(Path, Len(Path) - 1)
    Loop
    i = InStrRev(Path, "/")
    If i <= 1 Then FolderOf = "/" Else FolderOf = Left$(Path, i - 1)
End Function

Private Function StatOf(ByVal Path As String, ByRef St As StatBox) As Boolean
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Path, n)
    StatOf = (statx(AT_FDCWD, b, 0, &H7FF, VarPtr(St)) = 0)
    MemFree b
End Function

Private Function StatOpen(ByVal Fd As Long, ByRef St As StatBox) As Boolean
    Dim none As Long
    StatOpen = (statx(Fd, VarPtr(none), 4096, &H7FF, VarPtr(St)) = 0)       ' AT_EMPTY_PATH
End Function

' The kind of a file: 4 a folder, 8 an ordinary file, others are devices.
Private Function KindOf(ByRef St As StatBox) As Long
    KindOf = (MemInteger(VarPtr(St) + ST_MODE) And &HF000&) \ 4096
End Function

' ---------------------------------------------------------------- paths

' The whole path of Path: "\" as "/", a drive letter is the root, and a name that is not there in that case is the one that is
' there in another. "" when there is none (\\server\share).
Public Function SysFullPath(ByVal Path As String) As String
    SysFullPath = FullPath(Path, False)
End Function

' KeepName: the last name stays as given.
Private Function FullPath(ByVal Path As String, ByVal KeepName As Boolean) As String
    Dim s As String, d As String, i As LongLong, j As LongLong, at As String, part As String, found As String, st As StatBox
    If Left$(Path, 2) = "\\" Then Exit Function
    d = DeviceOf(Path)
    If d <> "" Then FullPath = d: Exit Function
    s = Replace(Path, "\", "/")
    If Mid$(s, 2, 1) = ":" Then
        d = UCase$(Left$(s, 1))
        If d >= "A" And d <= "Z" Then s = Mid$(s, 3)
    End If
    If Left$(s, 1) <> "/" Then
        at = Current()
        If at = "" Then Exit Function
        If s = "" Or s = "." Then FullPath = at: Exit Function
        If Right$(at, 1) <> "/" Then at = at & "/"
        s = at & s
    End If
    If InStr(s, "/.") > 0 Or InStr(s, "//") > 0 Then s = WithoutDots(s)
    FullPath = s
    If Not KeepName Then
        If StatOf(s, st) Then Exit Function
    End If
    ' name by name
    at = "/"
    i = 2
    Do While i <= Len(s)
        j = InStr(i, s, "/")
        If j = 0 Then j = Len(s) + 1
        part = Mid$(s, i, j - i)
        If j > Len(s) And KeepName Then at = at & part: Exit Do
        If part <> "" Then
            If Not StatOf(at & part, st) Then
                found = OtherCase(at, part)
                If found = "" Then at = at & Mid$(s, i): Exit Do
                part = found
            End If
            at = at & part
            If j <= Len(s) Then at = at & "/"
        End If
        i = j + 1
    Loop
    FullPath = at
End Function

' Path, which starts with "/", without "." and "..", and with one "/" where there are several. ".." takes away the name before it,
' as Windows does, and does not follow links; above the root is the root.
Private Function WithoutDots(ByVal Path As String) As String
    Dim p() As String, i As Long, n As Long, s As String
    p = Split(Path, "/")
    For i = 1 To UBound(p)
        Select Case p(i)
        Case "", "."
        Case ".."
            If n > 0 Then n = n - 1
        Case Else
            p(n) = p(i)
            n = n + 1
        End Select
    Next
    If n = 0 Then WithoutDots = "/": Exit Function
    For i = 0 To n - 1
        s = s & "/" & p(i)
    Next
    ' a "/" at the end stays
    If Right$(Path, 1) = "/" Then s = s & "/"
    WithoutDots = s
End Function

' The name in Folder that is Name in another case, the first in order when there are several; "" for none.
Private Function OtherCase(ByVal Folder As String, ByVal Name As String) As String
    Dim list As LongLong, n As String, a As Long, up As String
    up = UCase$(Name)
    If SysListStart(Folder, list) <> 0 Then Exit Function
    Do While SysListNext(list, n, a)
        If Len(n) = Len(up) Then
            If UCase$(n) = up Then
                If OtherCase = "" Or n < OtherCase Then OtherCase = n
            End If
        End If
    Loop
    SysListEnd list
End Function

' The device that Windows has under this name. (PRN, AUX, COMn and LPTn: a path that cannot be; SysFileOpen gives error 15.)
Private Function DeviceOf(ByVal Path As String) As String
    Dim s As String
    If Len(Path) < 3 Or Len(Path) > 5 Then Exit Function
    s = UCase$(Path)
    If Right$(s, 1) = ":" Then s = Left$(s, Len(s) - 1)
    Select Case s
    Case "NUL": DeviceOf = "/dev/null"
    Case "CON": DeviceOf = "/dev/tty"
    Case "PRN", "AUX": DeviceOf = "?"
    Case Else
        If Len(s) = 4 Then
            If (Left$(s, 3) = "COM" Or Left$(s, 3) = "LPT") And Right$(s, 1) >= "1" And Right$(s, 1) <= "9" Then DeviceOf = "?"
        End If
    End Select
End Function

' The current folder, "" when it is gone.
Private Function Current() As String
    Dim b As LongLong, size As LongLong
    size = 1024
    Do
        b = MemAlloc(size)
        If getcwd(b, size) <> 0 Then Exit Do
        MemFree b
        If SysLastError() <> 34 Then Exit Function     ' ERANGE
        size = size * 4
    Loop
    Current = Utf16Of(b)
    MemFree b
End Function

' What a DriveListBox shows: the root and what is mounted for the user below /media, /run/media and /mnt or comes over the network; and the
' kind of each (2 removable, 3 fixed, 4 network, 5 CD).
Public Function SysDriveList(ByRef Names() As String, ByRef Kinds() As Long) As Long
    Dim line As Variant, p() As String, k As Long, i As Long, n As Long
    ReDim Names(0 To 0): ReDim Kinds(0 To 0)
    Names(0) = "/": Kinds(0) = 3: n = 1
    For Each line In Split(TextOfFile("/proc/self/mounts"), vbLf)
        p = Split(line, " ")                                              ' the device, where, the kind of file system
        If UBound(p) >= 2 Then
            k = 0
            p(1) = MountName(p(1))
            If p(1) Like "/media/*" Or p(1) Like "/run/media/*" Then k = 2 Else If p(1) Like "/mnt/*" Then k = 3
            Select Case p(2)
            Case "nfs", "nfs4", "cifs", "smb3", "9p", "vboxsf", "fuse.sshfs", "fuse.vmhgfs-fuse": k = 4
            Case "iso9660", "udf": If k <> 0 Then k = 5
            End Select
            For i = 1 To n - 1
                If Names(i) = p(1) Then k = 0
            Next
            If k <> 0 Then
                ReDim Preserve Names(0 To n): ReDim Preserve Kinds(0 To n)
                Names(n) = p(1): Kinds(n) = k
                n = n + 1
            End If
        End If
    Next
    SysDriveList = n
End Function

' A blank and its like stand as \040 there.
Private Function MountName(ByVal Name As String) As String
    MountName = Replace(Replace(Replace(Name, "\040", " "), "\011", vbTab), "\134", "\")
End Function

' All of a file of the system, whose size nobody knows before.
Public Function TextOfFile(ByVal Path As String) As String
    Dim h As LongLong, dev As Boolean, b() As Byte, n As LongLong, got As LongLong
    If SysFileOpen(Path, 1, 0, False, h, dev) <> 0 Then Exit Function
    ReDim b(0 To 65535)
    Do
        got = CRead(h, VarPtr(b(n)), UBound(b) - n)
        If got <= 0 Then Exit Do
        n = n + got
        If n > UBound(b) - 4096 Then ReDim Preserve b(0 To n * 2)
    Loop
    SysFileClose h
    b(n) = 0
    TextOfFile = Utf16Of(VarPtr(b(0)))
End Function

' How well the drive Drive of the list fits Path, 0 for not at all: the longest one that Path is on.
Public Function SysDriveFits(ByVal Drive As String, ByVal Path As String) As Long
    If Path = Drive Or Left$(Path, Len(Drive) + 1) = Drive & "/" Or Drive = "/" And Left$(Path, 1) = "/" Then SysDriveFits = Len(Drive)
End Function

' The character between the folders of a path.
Public Function SysPathMark() As String
    SysPathMark = "/"
End Function

' ---------------------------------------------------------------- open files

' Opens the file: Access 1 reads, 2 writes, 3 both; Deny 1 lets no other UBE program read it, 2 write, 3 neither. One that is not
' there is made when Create is True. Device: it has no positions and no size.
Public Function SysFileOpen(ByVal Path As String, ByVal Access As Long, ByVal Deny As Long, ByVal Create As Boolean, _
    ByRef Handle As LongLong, ByRef Device As Boolean) As Long
    Dim b As LongLong, n As LongLong, st As StatBox, there As Boolean, flags As Long, fd As Long, e As Long, k As Long, limits(0 To 1) As LongLong
    If Path = "?" Then SysFileOpen = 15: Exit Function
    If Not LimitRaised Then
        If getrlimit(7, VarPtr(limits(0))) = 0 Then
            limits(0) = limits(1)
            k = setrlimit(7, VarPtr(limits(0)))
        End If
        LimitRaised = True
    End If
    there = StatOf(Path, st)
    Device = False
    If there Then
        If KindOf(st) = 4 Then
            ' (Windows says "path not found" when the name ends with the mark)
            If Right$(Path, 1) = "/" Then SysFileOpen = 3 Else SysFileOpen = 5
            Exit Function
        End If
        Device = (KindOf(st) <> 8)
    End If
    ' a file that is written is opened for reading too, as only then it can hold the marks
    If Access = 1 Then
        flags = 0
    ElseIf Access = 2 And Device Then
        flags = 1
    Else
        flags = O_RDWR
    End If
    flags = flags Or O_USUAL
    If Create Then flags = flags Or O_CREAT
    b = Utf8Of(Path, n)
    fd = OpenAt(b, flags)
    If fd < 0 And Access = 2 And flags <> (1 Or O_USUAL) And SysLastError() = EACCES Then fd = OpenAt(b, flags - 1)
    If fd < 0 Then e = PathError(Path)
    MemFree b
    If fd < 0 Then SysFileOpen = e: Exit Function
    Handle = fd
    If Device Then Exit Function
    ' its marks first, then a look at those of the others: two that shut each other out never both succeed
    For k = 1 To 3
        If MarkAll(fd, Access, Deny) Then Exit Function
        n = 0
        If k < 3 Then n = SysWaitWhile(VarPtr(n), 0, 1 + SysThreadId() Mod 3)
    Next
    k = CClose(fd)
    Handle = 0
    SysFileOpen = 32
End Function

Private Function OpenAt(ByVal Path As LongLong, ByVal Flags As Long) As Long
    Do
        OpenAt = COpen(Path, Flags, 438)
        If OpenAt >= 0 Then Exit Function
    Loop While SysLastError() = EINTR
End Function

' Sets the marks of the file; False (and none is set) when another open file shuts this one out.
Private Function MarkAll(ByVal Fd As Long, ByVal Access As Long, ByVal Deny As Long) As Boolean
    Dim mine As Long, k As Long, rc As Long, theirs As Long
    mine = Access + Deny * 4
    For k = 0 To 3
        If (mine And 2 ^ k) <> 0 Then rc = SetLock(Fd, F_RDLCK, MARKS + k, 1)
    Next
    theirs = Deny + Access * 4
    MarkAll = True
    For k = 0 To 3
        If (theirs And 2 ^ k) <> 0 Then
            If SysFileBlocked(Fd, MARKS + k, 1) Then MarkAll = False
        End If
    Next
    If Not MarkAll Then rc = SetLock(Fd, F_UNLCK, MARKS, 4)
End Function

Private Function SetLock(ByVal Fd As Long, ByVal Kind As Long, ByVal Position As LongLong, ByVal Length As LongLong) As Long
    Dim f(0 To 3) As LongLong                      ' struct flock: l_type, l_whence, l_start, l_len, l_pid
    f(0) = Kind
    f(1) = Position
    f(2) = Length
    If fcntl(Fd, F_OFD_SETLK, VarPtr(f(0))) <> 0 Then SetLock = WinError()
End Function

Public Function SysFileClose(ByVal Handle As LongLong) As Long
    If CClose(Handle) <> 0 Then SysFileClose = WinError()
End Function

' Reads up to Bytes bytes from Position on (-1: a device); Done is how many there were, fewer only at the end of the file or on a
' device.
Public Function SysFileRead(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Address As LongLong, _
    ByVal Bytes As LongLong, ByRef Done As LongLong) As Long
    Dim n As LongLong
    Done = 0
    Do While Done < Bytes
        If Position < 0 Then n = CRead(Handle, Address, Bytes) Else n = pread(Handle, Address + Done, Bytes - Done, Position + Done)
        If n < 0 Then
            If SysLastError() <> EINTR Then SysFileRead = WinError(): Exit Function
        Else
            Done = Done + n
            If n = 0 Or Position < 0 Then Exit Function
        End If
    Loop
End Function

' Writes Bytes bytes at Position (-1: a device).
Public Function SysFileWrite(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Address As LongLong, _
    ByVal Bytes As LongLong, ByRef Done As LongLong) As Long
    Dim n As LongLong
    Done = 0
    Do While Done < Bytes
        If Position < 0 Then
            n = CWrite(Handle, Address + Done, Bytes - Done)
        Else
            n = pwrite(Handle, Address + Done, Bytes - Done, Position + Done)
        End If
        If n < 0 Then
            If SysLastError() <> EINTR Then SysFileWrite = WinError(): Exit Function
        ElseIf n = 0 Then
            SysFileWrite = 112
            Exit Function
        Else
            Done = Done + n
        End If
    Loop
End Function

Public Function SysFileSize(ByVal Handle As LongLong, ByRef Size As LongLong) As Long
    Dim st As StatBox
    If StatOpen(Handle, st) Then Size = MemLongLong(VarPtr(st) + ST_SIZE) Else Size = 0: SysFileSize = WinError()
End Function

Public Function SysFileSetSize(ByVal Handle As LongLong, ByVal Size As LongLong) As Long
    If ftruncate(Handle, Size) <> 0 Then SysFileSetSize = WinError()
End Function

' What the system still holds of the file goes to the disk.
Public Sub SysFileSync(ByVal Handle As LongLong)
    Dim rc As Long
    rc = fsync(Handle)
End Sub

' Two numbers that no other file has.
Public Function SysFileId(ByVal Handle As LongLong, ByRef Id1 As LongLong, ByRef Id2 As LongLong) As Boolean
    Dim st As StatBox
    If Not StatOpen(Handle, st) Then Exit Function
    Id1 = MemLongLong(VarPtr(st) + ST_DEVICE)
    Id2 = MemLongLong(VarPtr(st) + ST_INODE)
    SysFileId = True
End Function

' The same of the file or folder Path; False when there is none.
Public Function SysPathId(ByVal Path As String, ByRef Id1 As LongLong, ByRef Id2 As LongLong) As Boolean
    Dim st As StatBox
    If Not StatOf(Path, st) Then Exit Function
    If KindOf(st) <> 8 And KindOf(st) <> 4 Then Exit Function
    Id1 = MemLongLong(VarPtr(st) + ST_DEVICE)
    Id2 = MemLongLong(VarPtr(st) + ST_INODE)
    SysPathId = True
End Function

' Locks Length bytes from Position on for this handle alone, or gives error 33 at once when another one has a lock there. (A file
' opened for reading can hold only a lock that others can hold too, so it looks first.)
Public Function SysFileLock(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Length As LongLong) As Long
    SysFileLock = SetLock(Handle, F_WRLCK, Position, Length)
    If SysFileLock <> 31 Then Exit Function        ' EBADF: it is not open for writing
    If SysFileBlocked(Handle, Position, Length) Then SysFileLock = 33 Else SysFileLock = SetLock(Handle, F_RDLCK, Position, Length)
End Function

Public Function SysFileUnlock(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Length As LongLong) As Long
    SysFileUnlock = SetLock(Handle, F_UNLCK, Position, Length)
End Function

' Whether another open file has a lock on these bytes (Linux itself would let this one read and write them).
Public Function SysFileBlocked(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Length As LongLong) As Boolean
    Dim f(0 To 3) As LongLong
    If Length <= 0 Then Exit Function
    f(0) = F_WRLCK
    f(1) = Position
    f(2) = Length
    If fcntl(Handle, F_OFD_GETLK, VarPtr(f(0))) <> 0 Then Exit Function
    SysFileBlocked = ((f(0) And &HFFFF&) <> F_UNLCK)
End Function

' The times of the file From (read, written) become those of the file Dest.
Public Sub SysFileStamp(ByVal From As LongLong, ByVal Dest As LongLong)
    Dim st As StatBox, t(0 To 3) As LongLong, p As LongLong, rc As Long
    If Not StatOpen(From, st) Then Exit Sub
    p = VarPtr(st)
    t(0) = MemLongLong(p + ST_ATIME)
    t(1) = MemLong(p + ST_ATIME + 8)
    t(2) = MemLongLong(p + ST_MTIME)
    t(3) = MemLong(p + ST_MTIME + 8)
    rc = futimens(Dest, VarPtr(t(0)))
End Sub

' ---------------------------------------------------------------- files by their path

' The attributes (Windows' numbers: 1 not writable, 2 a name that starts with ".", 16 a folder, 32 any other), the size and, when
' Fields is not 0, the time of the last change: local time as SysClock gives it.
Public Function SysPathInfo(ByVal Path As String, ByRef Attributes As Long, ByRef Size As LongLong, ByVal Fields As LongLong) As Long
    Dim st As StatBox, tm(0 To 15) As Long, p As LongLong
    If Not StatOf(Path, st) Then SysPathInfo = PathError(Path): Exit Function
    p = VarPtr(st)
    Attributes = HiddenOf(Mid$(Path, InStrRev(Path, "/") + 1))
    If KindOf(st) = 4 Then
        Attributes = Attributes Or 16
        Size = 0
    Else
        Attributes = Attributes Or 32
        Size = MemLongLong(p + ST_SIZE)
    End If
    If (MemInteger(p + ST_MODE) And 128) = 0 Then Attributes = Attributes Or 1
    If Fields = 0 Then Exit Function
    If localtime_r(p + ST_MTIME, VarPtr(tm(0))) = 0 Then SysPathInfo = 31: Exit Function
    MemLong(Fields) = tm(5) + 1900
    MemLong(Fields + 4) = tm(4) + 1
    MemLong(Fields + 8) = tm(3)
    MemLong(Fields + 12) = tm(2)
    MemLong(Fields + 16) = tm(1)
    MemLong(Fields + 20) = tm(0)
    MemLong(Fields + 24) = 0
End Function

Private Function HiddenOf(ByVal Name As String) As Long
    If Left$(Name, 1) = "." And Name <> "." And Name <> ".." Then HiddenOf = 2
End Function

' Only "not writable" is kept on Linux.
Public Function SysPathSetAttr(ByVal Path As String, ByVal Attributes As Long) As Long
    Dim st As StatBox, mode As Long, nw As Long, b As LongLong, n As LongLong
    If Not StatOf(Path, st) Then SysPathSetAttr = PathError(Path): Exit Function
    mode = MemInteger(VarPtr(st) + ST_MODE) And 4095
    If (Attributes And 1) <> 0 Then
        nw = mode And Not 146                      ' 0222
    ElseIf (mode And 128) = 0 Then
        nw = mode Or (146 And Not UserMask())
    Else
        nw = mode
    End If
    If nw = mode Then Exit Function
    b = Utf8Of(Path, n)
    If chmod(b, nw) <> 0 Then SysPathSetAttr = PathError(Path)
    MemFree b
End Function

' The user's umask. (Asking the system for it sets it too, for every thread: the text of the process's state has it.)
Private Function UserMask() As Long
    Dim s As String
    s = SysOwnState("Umask:")
    If s = "" Then UserMask = 18 Else UserMask = Val("&O" & s)
End Function

' What the system says of this process after the word What; "" when it does not say it.
Public Function SysOwnState(ByVal What As String) As String
    Dim h As LongLong, device As Boolean, b As LongLong, n As LongLong, s As String, i As LongLong, rc As Long
    If SysFileOpen("/proc/self/status", 1, 0, False, h, device) <> 0 Then Exit Function
    b = MemAlloc(4097)
    rc = SysFileRead(h, 0, b, 4096, n)
    rc = SysFileClose(h)
    s = Utf16Of(b)
    MemFree b
    i = InStr(1, s, vbLf & What)
    If i = 0 Then Exit Function
    s = Mid$(s, i + 1 + Len(What))
    i = InStr(1, s, vbLf)
    If i > 0 Then s = Left$(s, i - 1)
    SysOwnState = Trim$(Replace(s, vbTab, " "))
End Function

' Whether a UBE program has the file open.
Private Function InUse(ByVal PathAt As LongLong) As Boolean
    Dim fd As Long, rc As Long
    fd = OpenAt(PathAt, O_USUAL Or 2048)           ' O_NONBLOCK
    If fd < 0 Then Exit Function
    InUse = SysFileBlocked(fd, MARKS, 4)
    rc = CClose(fd)
End Function

Public Function SysFileDelete(ByVal Path As String) As Long
    Dim st As StatBox, b As LongLong, n As LongLong
    If Not StatOf(Path, st) Then
        ' (a link to nothing can go)
    ElseIf KindOf(st) = 4 Or (MemInteger(VarPtr(st) + ST_MODE) And 128) = 0 Then
        SysFileDelete = 5
        Exit Function
    End If
    b = Utf8Of(Path, n)
    If InUse(b) Then
        SysFileDelete = 32
    ElseIf unlink(b) <> 0 Then
        SysFileDelete = PathError(Path)
    End If
    MemFree b
End Function

' Gives a file or folder another path, a file also on another disk. NewPath is as the program gave it; one that is there stays:
' error 183.
Public Function SysFileMove(ByVal Path As String, ByVal NewPath As String) As Long
    Dim dest As String, there As String, st As StatBox, a As LongLong, b As LongLong, n As LongLong
    dest = FullPath(NewPath, True)
    If dest = "" Then SysFileMove = 53: Exit Function
    If Not StatOf(Path, st) Then SysFileMove = PathError(Path): Exit Function
    there = FullPath(NewPath, False)
    a = Utf8Of(Path, n)
    b = Utf8Of(dest, n)
    If there = Path Then
        ' itself, or its name in another case
        If CRename(a, b) <> 0 Then SysFileMove = PathError(dest)
    ElseIf StatOf(there, st) Then
        SysFileMove = 183
    ElseIf InUse(a) Then
        SysFileMove = 32
    ElseIf renameat2(AT_FDCWD, a, AT_FDCWD, b, 1) <> 0 Then
        SysFileMove = PathError(dest)
        If SysFileMove = 123 Then                  ' (a file system that cannot refuse to replace; it was looked at above)
            SysFileMove = 0
            If CRename(a, b) <> 0 Then SysFileMove = PathError(dest)
        End If
        If SysFileMove = 17 Then
            If StatOf(Path, st) Then
                If KindOf(st) = 8 Then SysFileMove = MoveFar(a, b, MemInteger(VarPtr(st) + ST_MODE) And 4095)
            End If
        End If
    End If
    MemFree a
    MemFree b
End Function

' To another disk: a copy, then the file goes.
Private Function MoveFar(ByVal A As LongLong, ByVal B As LongLong, ByVal Mode As Long) As Long
    Dim h1 As Long, h2 As Long, buf As LongLong, n As LongLong, m As LongLong, at As LongLong, rc As Long
    h1 = OpenAt(A, O_USUAL)
    If h1 < 0 Then MoveFar = WinError(): Exit Function
    h2 = OpenAt(B, O_USUAL Or O_RDWR Or O_CREAT Or O_EXCL)
    If h2 < 0 Then
        MoveFar = WinError()
        rc = CClose(h1)
        Exit Function
    End If
    buf = SysAlloc(1048576)
    If buf = 0 Then MoveFar = 8
    Do While MoveFar = 0
        MoveFar = SysFileRead(h1, at, buf, 1048576, n)
        If MoveFar <> 0 Or n = 0 Then Exit Do
        MoveFar = SysFileWrite(h2, at, buf, n, m)
        at = at + n
    Loop
    SysFree buf
    rc = fchmod(h2, Mode)
    SysFileStamp h1, h2
    rc = CClose(h1)
    If CClose(h2) <> 0 And MoveFar = 0 Then MoveFar = WinError()
    If MoveFar <> 0 Then
        rc = unlink(B)
    ElseIf unlink(A) <> 0 Then
        MoveFar = WinError()
        rc = unlink(B)
    End If
End Function

Public Function SysFolderMake(ByVal Path As String) As Long
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Path, n)
    If CMkdir(b, 511) <> 0 Then SysFolderMake = PathError(Path)
    MemFree b
End Function

Public Function SysFolderRemove(ByVal Path As String) As Long
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Path, n)
    If CRmdir(b) <> 0 Then SysFolderRemove = PathError(Path)
    MemFree b
End Function

' ---------------------------------------------------------------- the current folder and drive

Public Function SysFolderSet(ByVal Path As String) As Long
    Dim b As LongLong, n As LongLong
    b = Utf8Of(Path, n)
    If CChdir(b) <> 0 Then SysFolderSet = PathError(Path)
    MemFree b
End Function

' ChDrive: a letter is the root, where every folder lies, so nothing changes; a path is the disk it is on. 5 for a text that names
' no drive, 15 for a path that is not there.
Public Function SysDriveSet(ByVal Drive As String) As Long
    Dim root As String
    SysDriveSet = DriveRoot(Drive, root)
    If SysDriveSet <> 0 Then Exit Function
    If Not LiesOn(Current(), root) Then SysDriveSet = SysFolderSet(root)
End Function

' CurDir: the current folder when it lies on Drive, else the drive's first folder. The errors are SysDriveSet's.
Public Function SysFolderGet(ByVal Drive As String, ByRef Path As String) As Long
    Dim root As String
    Path = Current()
    If Drive = "" Then Exit Function
    SysFolderGet = DriveRoot(Drive, root)
    If SysFolderGet <> 0 Then Exit Function
    If Not LiesOn(Path, root) Then Path = root
End Function

Private Function LiesOn(ByVal Folder As String, ByVal Root As String) As Boolean
    LiesOn = (Root = "/" Or Folder = Root Or Left$(Folder, Len(Root) + 1) = Root & "/")
End Function

' The folder where the disk of Drive starts.
Private Function DriveRoot(ByVal Drive As String, ByRef Root As String) As Long
    Dim d As String, st As StatBox, up As StatBox
    d = UCase$(Left$(Drive, 1))
    If d >= "A" And d <= "Z" Then Root = "/": Exit Function
    If d <> "/" And d <> "\" Then DriveRoot = 5: Exit Function
    Root = SysFullPath(Drive)
    If Root = "" Then DriveRoot = 15: Exit Function
    If Not StatOf(Root, st) Then DriveRoot = 15: Exit Function
    Do While Len(Root) > 1 And Right$(Root, 1) = "/"
        Root = Left$(Root, Len(Root) - 1)
    Loop
    Do While Root <> "/"
        If Not StatOf(FolderOf(Root), up) Then Exit Do
        If MemLongLong(VarPtr(up) + ST_DEVICE) <> MemLongLong(VarPtr(st) + ST_DEVICE) Then Exit Do
        Root = FolderOf(Root)
    Loop
End Function

' The name given to the disk that Path is on: none here.
Public Function SysVolumeLabel(ByVal Path As String) As String
End Function

' ---------------------------------------------------------------- the names in a folder

' Starts to read the folder Path (which ends with "/"). SysListNext gives the names one by one, then False; SysListEnd closes it.
Public Function SysListStart(ByVal Path As String, ByRef List As LongLong) As Long
    Dim b As LongLong, n As LongLong, d As LongLong
    b = Utf8Of(Path, n)
    d = opendir(b)
    If d = 0 Then
        SysListStart = PathError(Path & "x")
        MemFree b
        Exit Function
    End If
    List = MemAlloc(16)
    MemLongLong(List) = d
    MemLongLong(List + 8) = b
End Function

Public Function SysListNext(ByVal List As LongLong, ByRef Name As String, ByRef Attributes As Long) As Boolean
    Dim e As LongLong, st As StatBox
    e = readdir(MemLongLong(List))
    If e = 0 Then Exit Function
    Name = Utf16Of(e + 19)
    Attributes = HiddenOf(Name)
    Select Case MemByte(e + 18)
    Case 4: Attributes = Attributes Or 16
    Case 0, 10                                     ' DT_UNKNOWN, DT_LNK
        If StatOf(Utf16Of(MemLongLong(List + 8)) & Name, st) Then
            If KindOf(st) = 4 Then Attributes = Attributes Or 16
        End If
    End Select
    SysListNext = True
End Function

Public Sub SysListEnd(ByVal List As LongLong)
    Dim rc As Long
    rc = closedir(MemLongLong(List))
    MemFree MemLongLong(List + 8)
    MemFree List
End Sub

' The name of the file or folder Path as it is written there, and its attributes; False when there is none.
Public Function SysPathName(ByVal Path As String, ByRef Name As String, ByRef Attributes As Long) As Boolean
    Dim st As StatBox
    If Path = "" Or Right$(Path, 1) = "/" Then Exit Function
    If Not StatOf(Path, st) Then Exit Function
    Name = Mid$(Path, InStrRev(Path, "/") + 1)
    Attributes = HiddenOf(Name)
    If KindOf(st) = 4 Then Attributes = Attributes Or 16
    SysPathName = True
End Function
