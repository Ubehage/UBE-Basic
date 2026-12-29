Attribute VB_Name = "SysFiles"
' The Windows side of files and folders (vb6-lang/13-files.md). Only std-lib sees these names (Internal= in WinLib.ube).
' lin-lib has a module with the same procedures. Functions As Long give 0, or an error number of Windows (on both systems):
' Files.OsError makes VB6's number of it. Paths are those SysFullPath gave.
Option Explicit

Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, _
    ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function GetFullPathNameW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal nBufferLength As Long, _
    ByVal lpBuffer As LongPtr, ByVal lpFilePart As LongPtr) As Long
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function GetFileType Lib "kernel32" (ByVal hFile As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfBytesToRead As Long, ByVal lpNumberOfBytesRead As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfBytesToWrite As Long, ByVal lpNumberOfBytesWritten As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function GetFileSizeEx Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpFileSize As LongPtr) As Long
Private Declare Function SetFileInformationByHandle Lib "kernel32" (ByVal hFile As LongPtr, ByVal FileInformationClass As Long, _
    ByVal lpFileInformation As LongPtr, ByVal dwBufferSize As Long) As Long
Private Declare Function FlushFileBuffers Lib "kernel32" (ByVal hFile As LongPtr) As Long
Private Declare Function GetFileInformationByHandle Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpFileInformation As LongPtr) As Long
Private Declare Function LockFileEx Lib "kernel32" (ByVal hFile As LongPtr, ByVal dwFlags As Long, ByVal dwReserved As Long, _
    ByVal nNumberOfBytesToLockLow As Long, ByVal nNumberOfBytesToLockHigh As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function UnlockFileEx Lib "kernel32" (ByVal hFile As LongPtr, ByVal dwReserved As Long, _
    ByVal nNumberOfBytesToUnlockLow As Long, ByVal nNumberOfBytesToUnlockHigh As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function GetFileAttributesExW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal fInfoLevelId As Long, _
    ByVal lpFileInformation As LongPtr) As Long
Private Declare Function SetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwFileAttributes As Long) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, _
    ByVal dwFlags As Long) As Long
Private Declare Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare Function RemoveDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr) As Long
Private Declare Function SetCurrentDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr) As Long
Private Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Private Declare Function GetDriveTypeW Lib "kernel32" (ByVal lpRootPathName As LongPtr) As Long
Private Declare Function WNetGetConnectionW Lib "mpr" (ByVal lpLocalName As LongPtr, ByVal lpRemoteName As LongPtr, ByVal lpnLength As LongPtr) As Long
Private Declare Function GetVolumePathNameW Lib "kernel32" (ByVal lpszFileName As LongPtr, ByVal lpszVolumePathName As LongPtr, _
    ByVal cchBufferLength As Long) As Long
Private Declare Function GetVolumeInformationW Lib "kernel32" (ByVal lpRootPathName As LongPtr, ByVal lpVolumeNameBuffer As LongPtr, _
    ByVal nVolumeNameSize As Long, ByVal lpVolumeSerialNumber As LongPtr, ByVal lpMaximumComponentLength As LongPtr, _
    ByVal lpFileSystemFlags As LongPtr, ByVal lpFileSystemNameBuffer As LongPtr, ByVal nFileSystemNameSize As Long) As Long
Private Declare Function FindFirstFileExW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal fInfoLevelId As Long, _
    ByVal lpFindFileData As LongPtr, ByVal fSearchOp As Long, ByVal lpSearchFilter As LongPtr, ByVal dwAdditionalFlags As Long) As LongPtr
Private Declare Function FindNextFileW Lib "kernel32" (ByVal hFindFile As LongPtr, ByVal lpFindFileData As LongPtr) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
Private Declare Function GetFileTime Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpCreationTime As LongPtr, _
    ByVal lpLastAccessTime As LongPtr, ByVal lpLastWriteTime As LongPtr) As Long
Private Declare Function SetFileTime Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpCreationTime As LongPtr, _
    ByVal lpLastAccessTime As LongPtr, ByVal lpLastWriteTime As LongPtr) As Long
Private Declare Function FileTimeToSystemTime Lib "kernel32" (ByVal lpFileTime As LongPtr, ByVal lpSystemTime As LongPtr) As Long
Private Declare Function SystemTimeToTzSpecificLocalTimeEx Lib "kernel32" (ByVal lpTimeZoneInformation As LongPtr, _
    ByVal lpUniversalTime As LongPtr, ByVal lpLocalTime As LongPtr) As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, ByVal lpMode As LongPtr) As Long
Private Declare Function WriteConsoleW Lib "kernel32" (ByVal hConsoleOutput As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfCharsToWrite As Long, ByVal lpNumberOfCharsWritten As LongPtr, ByVal lpReserved As LongPtr) As Long
Private Declare Function ReadConsoleW Lib "kernel32" (ByVal hConsoleInput As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfCharsToRead As Long, ByVal lpNumberOfCharsRead As LongPtr, ByVal pInputControl As LongPtr) As Long

Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_FLAG_BACKUP_SEMANTICS As Long = &H2000000
Private Const ONE_CALL As LongLong = 1073741824    ' the most bytes given to Windows at once

Private Function LastError() As Long
    LastError = GetLastError()
    If LastError = 0 Then LastError = 31         ' ERROR_GEN_FAILURE: a failure without a number
End Function

' ---------------------------------------------------------------- paths

' The whole path of Path from the drive on: Windows' own rules ("..", trailing dots and blanks, "/" as "\"). One too long for them
' gets the prefix that lifts the limit. "" when there is none.
Public Function SysFullPath(ByVal Path As String) As String
    Dim n As Long, k As Long, b As LongLong
    n = GetFullPathNameW(StrPtr(Path), 0, 0, 0)
    If n = 0 Then Exit Function
    b = StrAlloc(n * 2)
    k = GetFullPathNameW(StrPtr(Path), n, b, 0)
    If k >= n Then k = 0                          ' (another thread changed the folder just now)
    MemLongLong(b - 8) = k * 2
    MemInteger(b + k * 2) = 0
    SysFullPath = StrTake(b)
    If k < 248 Then Exit Function
    If Left$(SysFullPath, 4) = "\\?\" Or Left$(SysFullPath, 4) = "\\.\" Then Exit Function
    If Left$(SysFullPath, 2) = "\\" Then SysFullPath = "\\?\UNC" & Mid$(SysFullPath, 2) Else SysFullPath = "\\?\" & SysFullPath
End Function

' The character between the folders of a path.
Public Function SysPathMark() As String
    SysPathMark = "\"
End Function

' ---------------------------------------------------------------- open files

' Opens the file: Access 1 reads, 2 writes, 3 both; Deny 1 lets no other program read it, 2 write, 3 neither. One that is not there
' is made when Create is True. Device: it has no positions and no size.
Public Function SysFileOpen(ByVal Path As String, ByVal Access As Long, ByVal Deny As Long, ByVal Create As Boolean, _
    ByRef Handle As LongLong, ByRef Device As Boolean) As Long
    Dim a As Long, share As Long, how As Long
    If (Access And 1) <> 0 Then a = GENERIC_READ
    If (Access And 2) <> 0 Then a = a Or GENERIC_WRITE
    If (Deny And 1) = 0 Then share = 1
    If (Deny And 2) = 0 Then share = share Or 2
    If Create Then how = 4 Else how = 3
    If Len(Path) = 7 Then
        ' the console: opened for both, as only then the system tells that it is one
        If UCase$(Path) = "\\.\CON" Then
            If (Access And 2) <> 0 Then Path = "CONOUT$" Else Path = "CONIN$"
            a = GENERIC_READ Or GENERIC_WRITE
            share = 3
            how = 3
        End If
    End If
    Handle = CreateFileW(StrPtr(Path), a, share, 0, how, 128, 0)
    If Handle = -1 Then Handle = 0: SysFileOpen = LastError(): Exit Function
    Device = (GetFileType(Handle) <> 1)
End Function

Public Function SysFileClose(ByVal Handle As LongLong) As Long
    If CloseHandle(Handle) = 0 Then SysFileClose = LastError()
End Function

' Reads up to Bytes bytes from Position on (-1: a device); Done is how many there were, fewer only at the end of the file or on a
' device.
Public Function SysFileRead(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Address As LongLong, _
    ByVal Bytes As LongLong, ByRef Done As LongLong) As Long
    Dim o(0 To 3) As LongLong, n As Long, k As Long, e As Long, at As LongLong
    Done = 0
    Do While Done < Bytes
        If Position < 0 Then
            If GetConsoleMode(Handle, VarPtr(k)) <> 0 Then SysFileRead = ConsoleRead(Handle, Address, Bytes, Done): Exit Function
        End If
        If Bytes - Done > ONE_CALL Then k = ONE_CALL Else k = Bytes - Done
        o(2) = Position + Done
        If Position >= 0 Then at = VarPtr(o(0))
        If ReadFile(Handle, Address + Done, k, VarPtr(n), at) = 0 Then
            e = GetLastError()
            If e <> 38 And e <> 109 Then SysFileRead = e      ' (the end of the file, or of a pipe)
            Exit Function
        End If
        Done = Done + n
        If n = 0 Or Position < 0 Then Exit Function
    Loop
End Function

' A console takes and gives characters, not bytes: the UTF-8 of Files goes both ways through these two.
Private Function ConsoleWrite(ByVal Handle As LongLong, ByVal Address As LongLong, ByVal Bytes As LongLong) As Long
    Dim u(0 To 2047) As Integer, n As Long, k As Long, wrote As Long
    Do While Bytes > 0
        ' (whole characters only)
        If Bytes > 2000 Then n = 2000 Else n = Bytes
        If n < Bytes Then
            Do While n > 1997 And (MemByte(Address + n) And 192) = 128
                n = n - 1
            Loop
        End If
        k = MultiByteToWideChar(65001, 0, Address, n, VarPtr(u(0)), 2048)
        If WriteConsoleW(Handle, VarPtr(u(0)), k, VarPtr(wrote), 0) = 0 Then ConsoleWrite = LastError(): Exit Function
        Address = Address + n
        Bytes = Bytes - n
    Loop
End Function

Private Function ConsoleRead(ByVal Handle As LongLong, ByVal Address As LongLong, ByVal Bytes As LongLong, ByRef Done As LongLong) As Long
    Dim u(0 To 2047) As Integer, n As Long, k As Long
    ' (a unit is 3 bytes at most; one is kept free for the second half of a character that needs two)
    If Bytes \ 3 > 2048 Then k = 2047 Else k = Bytes \ 3 - 1
    If k < 1 Then k = 1
    If ReadConsoleW(Handle, VarPtr(u(0)), k, VarPtr(n), 0) = 0 Then ConsoleRead = LastError(): Exit Function
    If n > 0 Then
        If (u(n - 1) And &HFC00) = &HD800 Then
            If ReadConsoleW(Handle, VarPtr(u(n)), 1, VarPtr(k), 0) = 0 Then ConsoleRead = LastError(): Exit Function
            n = n + k
        End If
    End If
    ' Ctrl-Z at the start of a line ends the input
    If n = 0 Or u(0) = 26 Then Exit Function
    Done = WideCharToMultiByte(65001, 0, VarPtr(u(0)), n, Address, Bytes, 0, 0)
End Function

' Writes Bytes bytes at Position (-1: a device).
Public Function SysFileWrite(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Address As LongLong, _
    ByVal Bytes As LongLong, ByRef Done As LongLong) As Long
    Dim o(0 To 3) As LongLong, n As Long, k As Long, at As LongLong
    Done = 0
    If Position < 0 Then
        If GetConsoleMode(Handle, VarPtr(k)) <> 0 Then SysFileWrite = ConsoleWrite(Handle, Address, Bytes): Done = Bytes: Exit Function
    End If
    Do While Done < Bytes
        If Bytes - Done > ONE_CALL Then k = ONE_CALL Else k = Bytes - Done
        o(2) = Position + Done
        If Position >= 0 Then at = VarPtr(o(0))
        If WriteFile(Handle, Address + Done, k, VarPtr(n), at) = 0 Then SysFileWrite = LastError(): Exit Function
        If n = 0 Then SysFileWrite = 112: Exit Function
        Done = Done + n
    Loop
End Function

Public Function SysFileSize(ByVal Handle As LongLong, ByRef Size As LongLong) As Long
    If GetFileSizeEx(Handle, VarPtr(Size)) = 0 Then Size = 0: SysFileSize = LastError()
End Function

Public Function SysFileSetSize(ByVal Handle As LongLong, ByVal Size As LongLong) As Long
    If SetFileInformationByHandle(Handle, 6, VarPtr(Size), 8) = 0 Then SysFileSetSize = LastError()     ' FileEndOfFileInfo
End Function

' What the system still holds of the file goes to the disk.
Public Sub SysFileSync(ByVal Handle As LongLong)
    FlushFileBuffers Handle
End Sub

' Two numbers that no other file has.
Public Function SysFileId(ByVal Handle As LongLong, ByRef Id1 As LongLong, ByRef Id2 As LongLong) As Boolean
    Dim b(0 To 12) As Long
    If GetFileInformationByHandle(Handle, VarPtr(b(0))) = 0 Then Exit Function
    Id1 = b(7)
    Id2 = CLngLng(b(11)) * 4294967296^ + (b(12) And &HFFFFFFFF^)
    SysFileId = True
End Function

' The same of the file or folder Path; False when there is none.
Public Function SysPathId(ByVal Path As String, ByRef Id1 As LongLong, ByRef Id2 As LongLong) As Boolean
    Dim h As LongLong
    h = CreateFileW(StrPtr(Path), 0, 7, 0, 3, FILE_FLAG_BACKUP_SEMANTICS, 0)
    If h = -1 Then Exit Function
    If GetFileType(h) = 1 Then SysPathId = SysFileId(h, Id1, Id2)
    CloseHandle h
End Function

' Locks Length bytes from Position on for this handle alone, or gives error 33 at once when another one has a lock there.
Public Function SysFileLock(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Length As LongLong) As Long
    Dim o(0 To 3) As LongLong
    o(2) = Position
    If LockFileEx(Handle, 3, 0, LowPart(Length), Length \ 4294967296^, VarPtr(o(0))) = 0 Then SysFileLock = LastError()
End Function

Public Function SysFileUnlock(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Length As LongLong) As Long
    Dim o(0 To 3) As LongLong
    o(2) = Position
    If UnlockFileEx(Handle, 0, LowPart(Length), Length \ 4294967296^, VarPtr(o(0))) = 0 Then SysFileUnlock = LastError()
End Function

Private Function LowPart(ByVal V As LongLong) As Long
    LowPart = MemLong(VarPtr(V))
End Function

' Whether another open file has a lock on these bytes. Windows refuses to read and write them itself.
Public Function SysFileBlocked(ByVal Handle As LongLong, ByVal Position As LongLong, ByVal Length As LongLong) As Boolean
End Function

' The times of the file From (made, read, written) become those of the file Dest.
Public Sub SysFileStamp(ByVal From As LongLong, ByVal Dest As LongLong)
    Dim t(0 To 2) As LongLong
    If GetFileTime(From, VarPtr(t(0)), VarPtr(t(1)), VarPtr(t(2))) = 0 Then Exit Sub
    SetFileTime Dest, VarPtr(t(0)), VarPtr(t(1)), VarPtr(t(2))
End Sub

' ---------------------------------------------------------------- files by their path

' The attributes (Windows' numbers), the size and, when Fields is not 0, the time of the last change: local time as SysClock gives it.
Public Function SysPathInfo(ByVal Path As String, ByRef Attributes As Long, ByRef Size As LongLong, ByVal Fields As LongLong) As Long
    Dim b(0 To 8) As Long, u(0 To 7) As Integer, t(0 To 7) As Integer
    If GetFileAttributesExW(StrPtr(Path), 0, VarPtr(b(0))) = 0 Then SysPathInfo = LastError(): Exit Function
    Attributes = b(0)
    Size = CLngLng(b(7)) * 4294967296^ + (b(8) And &HFFFFFFFF^)
    If Fields = 0 Then Exit Function
    If FileTimeToSystemTime(VarPtr(b(5)), VarPtr(u(0))) = 0 Then SysPathInfo = LastError(): Exit Function
    If SystemTimeToTzSpecificLocalTimeEx(0, VarPtr(u(0)), VarPtr(t(0))) = 0 Then SysPathInfo = LastError(): Exit Function
    MemLong(Fields) = t(0)
    MemLong(Fields + 4) = t(1)
    MemLong(Fields + 8) = t(3)
    MemLong(Fields + 12) = t(4)
    MemLong(Fields + 16) = t(5)
    MemLong(Fields + 20) = t(6)
    MemLong(Fields + 24) = t(7)
End Function

Public Function SysPathSetAttr(ByVal Path As String, ByVal Attributes As Long) As Long
    If Attributes = 0 Then Attributes = 128
    If SetFileAttributesW(StrPtr(Path), Attributes) = 0 Then SysPathSetAttr = LastError()
End Function

Public Function SysFileDelete(ByVal Path As String) As Long
    If DeleteFileW(StrPtr(Path)) = 0 Then SysFileDelete = LastError()
End Function

' Gives a file or folder another path, a file also on another drive. NewPath is as the program gave it; one that is
' there stays: error 183.
Public Function SysFileMove(ByVal Path As String, ByVal NewPath As String) As Long
    NewPath = SysFullPath(NewPath)
    If MoveFileExW(StrPtr(Path), StrPtr(NewPath), 2) = 0 Then SysFileMove = LastError()
End Function

Public Function SysFolderMake(ByVal Path As String) As Long
    If CreateDirectoryW(StrPtr(Path), 0) = 0 Then SysFolderMake = LastError()
End Function

Public Function SysFolderRemove(ByVal Path As String) As Long
    If RemoveDirectoryW(StrPtr(Path)) = 0 Then SysFolderRemove = LastError()
End Function

' ---------------------------------------------------------------- the current folder and drive

' ChDir: the folder becomes the current one of its drive; the current drive stays.
Public Function SysFolderSet(ByVal Path As String) As Long
    Dim old As String, now As String
    old = SysFullPath(".")
    If SetCurrentDirectoryW(StrPtr(Path)) = 0 Then SysFolderSet = LastError(): Exit Function
    now = SysFullPath(".")
    If Mid$(now, 2, 1) <> ":" Then Exit Function
    SetEnvironmentVariableW StrPtr("=" & UCase$(Left$(now, 1)) & ":"), StrPtr(now)
    If Mid$(old, 2, 1) = ":" And UCase$(Left$(old, 1)) <> UCase$(Left$(now, 1)) Then SetCurrentDirectoryW StrPtr(old)
End Function

' ChDrive: 5 for a text that names no drive, 15 for a drive that is not there.
Public Function SysDriveSet(ByVal Drive As String) As Long
    Dim now As String, there As String
    SysDriveSet = DriveCheck(Drive)
    If SysDriveSet <> 0 Then Exit Function
    now = SysFullPath(".")
    If Mid$(now, 2, 1) = ":" Then
        If UCase$(Left$(now, 1)) = Drive Then Exit Function
        SetEnvironmentVariableW StrPtr("=" & UCase$(Left$(now, 1)) & ":"), StrPtr(now)
    End If
    there = SysFullPath(Drive & ":")
    If SetCurrentDirectoryW(StrPtr(there)) <> 0 Then Exit Function
    there = Drive & ":\"
    If SetCurrentDirectoryW(StrPtr(there)) = 0 Then SysDriveSet = 15
End Function

' CurDir: the current folder of Drive, of the current one for "". The errors are SysDriveSet's.
Public Function SysFolderGet(ByVal Drive As String, ByRef Path As String) As Long
    If Drive = "" Then Path = SysFullPath("."): Exit Function
    SysFolderGet = DriveCheck(Drive)
    If SysFolderGet = 0 Then Path = SysFullPath(Drive & ":")
End Function

' Drive becomes its letter.
Private Function DriveCheck(ByRef Drive As String) As Long
    Dim root As String
    Drive = UCase$(Left$(Drive, 1))
    If Drive < "A" Or Drive > "Z" Then DriveCheck = 5: Exit Function
    root = Drive & ":\"
    If GetDriveTypeW(StrPtr(root)) < 2 Then DriveCheck = 15
End Function

' The drives as a DriveListBox shows them: "c: [Label]", and the kind of each (2 removable, 3 fixed, 4 network, 5 CD, 6 memory).
Public Function SysDriveList(ByRef Names() As String, ByRef Kinds() As Long) As Long
    Dim i As Long, k As Long, n As Long, d As String, s As String, t() As Integer, size As Long
    ReDim Names(0 To 25)
    ReDim Kinds(0 To 25)
    For i = 0 To 25
        d = ChrW$(97 + i) & ":"
        s = d & "\"
        k = GetDriveTypeW(StrPtr(s))
        If k >= 2 Then
            s = ""
            If k = 3 Or k = 6 Then
                s = SysVolumeLabel(d & "\")
            ElseIf k = 4 Then
                size = 2000
                ReDim t(0 To size)
                If WNetGetConnectionW(StrPtr(d), VarPtr(t(0)), VarPtr(size)) = 0 Then s = TextAt(VarPtr(t(0)))
            End If
            If s <> "" Then s = " [" & s & "]"
            Names(n) = d & s
            Kinds(n) = k
            n = n + 1
        End If
    Next
    SysDriveList = n
End Function

' How well the drive Drive of the list fits Path, 0 for not at all: the letter counts.
Public Function SysDriveFits(ByVal Drive As String, ByVal Path As String) As Long
    If StrComp(Left$(Drive, 1), Left$(Path, 1), vbTextCompare) = 0 Then SysDriveFits = 1
End Function

' The name given to the disk that Path is on.
Public Function SysVolumeLabel(ByVal Path As String) As String
    Dim b As LongLong, n As Long, t(0 To 300) As Integer
    n = Len(Path) + 4
    b = MemAlloc(n * 2)
    If GetVolumePathNameW(StrPtr(Path), b, n) <> 0 Then
        If GetVolumeInformationW(b, VarPtr(t(0)), 300, 0, 0, 0, 0, 0) <> 0 Then SysVolumeLabel = TextAt(VarPtr(t(0)))
    End If
    MemFree b
End Function

Private Function TextAt(ByVal P As LongLong) As String
    Dim n As LongLong, s As LongLong
    Do While MemInteger(P + n * 2) <> 0
        n = n + 1
    Loop
    s = StrAlloc(n * 2)
    If n > 0 Then MemCopy s, P, n * 2
    TextAt = StrTake(s)
End Function

' ---------------------------------------------------------------- the names in a folder

' Starts to read the folder Path (which ends with "\"). SysListNext gives the names one by one, then False; SysListEnd closes it.
Public Function SysListStart(ByVal Path As String, ByRef List As LongLong) As Long
    Dim h As LongLong, s As String
    List = MemAlloc(616)                         ' the handle, whether an entry waits, the WIN32_FIND_DATAW
    s = Path & "*"
    h = FindFirstFileExW(StrPtr(s), 1, List + 16, 0, 0, 2)     ' FindExInfoBasic, FIND_FIRST_EX_LARGE_FETCH
    If h = -1 Then
        SysListStart = LastError()
        MemFree List
        List = 0
        Exit Function
    End If
    MemLongLong(List) = h
    MemLongLong(List + 8) = 1
End Function

Public Function SysListNext(ByVal List As LongLong, ByRef Name As String, ByRef Attributes As Long) As Boolean
    If MemLongLong(List + 8) = 0 Then
        If FindNextFileW(MemLongLong(List), List + 16) = 0 Then Exit Function
    End If
    MemLongLong(List + 8) = 0
    Attributes = MemLong(List + 16)
    Name = TextAt(List + 60)
    SysListNext = True
End Function

Public Sub SysListEnd(ByVal List As LongLong)
    FindClose MemLongLong(List)
    MemFree List
End Sub

' The name of the file or folder Path as it is written there, and its attributes; False when there is none.
Public Function SysPathName(ByVal Path As String, ByRef Name As String, ByRef Attributes As Long) As Boolean
    Dim h As LongLong, b(0 To 147) As Long
    h = FindFirstFileExW(StrPtr(Path), 1, VarPtr(b(0)), 0, 0, 0)
    If h = -1 Then Exit Function
    FindClose h
    Attributes = b(0)
    Name = TextAt(VarPtr(b(11)))
    SysPathName = True
End Function
