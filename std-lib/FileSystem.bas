Attribute VB_Name = "FileSystem"
' VB6's FileSystem module (vb6-lang/13-files.md): the functions a program calls for files, folders and disks. The statements
' with syntax of their own (Open, Print #, Get ...) are calls of Files and FileRecords that the compiler makes.
Option Explicit

Public Enum VbFileAttribute
    vbNormal = 0
    vbReadOnly = 1
    vbHidden = 2
    vbSystem = 4
    vbVolume = 8
    vbDirectory = 16
    vbArchive = 32
    vbAlias = 64
End Enum

' ---------------------------------------------------------------- open files

Public Function FreeFile(Optional ByVal RangeNumber As Long = 0) As Integer
    FreeFile = FilesFree(RangeNumber)
End Function

' ReturnType 1: how the file was opened (1 Input, 2 Output, 4 Random, 8 Append, 32 Binary); 2: the system's handle.
Public Function FileAttr(ByVal FileNumber As Long, Optional ByVal ReturnType As Long = 1) As LongPtr
    FileAttr = FilesAttr(FileNumber, ReturnType)
End Function

' VBA.Width, the statement as a procedure. (Without VBA. the name is free, as in VB6: Compilation.DropQualifiers.)
Public Sub [@Width](ByVal FileNumber As Long, ByVal Width As LongLong)
    FilesWidth FileNumber, Width
End Sub

Public Function EOF(ByVal FileNumber As Long) As Boolean
    EOF = FilesEof(FileNumber)
End Function

Public Function LOF(ByVal FileNumber As Long) As LongLong
    LOF = FilesLof(FileNumber)
End Function

Public Function Loc(ByVal FileNumber As Long) As LongLong
    Loc = FilesLoc(FileNumber)
End Function

Public Function Seek(ByVal FileNumber As Long) As LongLong
    Seek = FilesSeek(FileNumber)
End Function

Public Function Input(ByVal Number As LongLong, ByVal FileNumber As Long) As String
    Input = FilesText(FileNumber, Number)
End Function

Public Function InputB(ByVal Number As LongLong, ByVal FileNumber As Long) As String
    InputB = FilesBytes(FileNumber, Number)
End Function

' Closes every file and makes the system write them to the disk.
Public Sub Reset()
    FilesCloseAll True
End Sub

' Writes what waits in the buffers of every file (Flush #n: of one).
Public Sub Flush()
    FilesFlushAll
End Sub

' ---------------------------------------------------------------- files by their path

Public Function FileLen(PathName As String) As LongLong
    Dim a As Long, e As Long
    e = SysPathInfo(OnePath(PathName, 53), a, FileLen, 0)
    If e <> 0 Then RaiseNumber OsError(e)
End Function

Public Function FileDateTime(PathName As String) As Date
    Dim a As Long, e As Long, n As LongLong, t(0 To 6) As Long
    e = SysPathInfo(OnePath(PathName, 53), a, n, VarPtr(t(0)))
    If e <> 0 Then RaiseNumber OsError(e)
    FileDateTime = DateMake(DayNumber(t(0), t(1), t(2)), (t(3) * 60 + t(4)) * 60 + t(5))
End Function

Public Function GetAttr(PathName As String) As VbFileAttribute
    Dim a As Long, e As Long, n As LongLong
    e = SysPathInfo(OnePath(PathName, 53), a, n, 0)
    If e <> 0 Then RaiseNumber OsError(e)
    If a = 128 Then a = 0
    GetAttr = a
End Function

Public Sub SetAttr(PathName As String, ByVal Attributes As VbFileAttribute)
    Dim p As String, e As Long
    p = OnePath(PathName, 53)
    If (Attributes And Not 39) <> 0 Then RaiseNumber 5
    If FileIsOpen(p, 1) Then RaiseNumber 55
    e = SysPathSetAttr(p, Attributes)
    Select Case e
    Case 0
    Case 5, 19, 53, 87: RaiseNumber 75
    Case Else: RaiseNumber 53
    End Select
End Sub

' Deletes the files a path or a pattern names, but no hidden ones, system files or folders.
Public Sub Kill(PathName As String)
    Dim f As String, names() As String, n As LongLong, k As LongLong, e As Long, p As String
    If PathName = "" Then RaiseNumber 53
    n = FolderNames(PathName, 0, f, names, e)
    If e <> 0 Then RaiseNumber e
    If n = 0 Then RaiseNumber 53
    For k = 0 To n - 1
        p = SysFullPath(f & names(k))
        If FileIsOpen(p, 0) Then RaiseNumber 55
        e = SysFileDelete(p)
        If e <> 0 Then RaiseNumber OsError(e)
    Next
End Sub

' Copies a file with its times. What the target had is gone also when the copy fails.
Public Sub FileCopy(Source As String, Destination As String)
    Dim a As String, b As String, h1 As LongLong, h2 As LongLong, dev As Boolean, e As Long, buf As LongLong, at As LongLong
    Dim n As LongLong, m As LongLong
    Const PIECE As LongLong = 1048576
    b = OnePath(Destination, 75)
    If FileIsOpen(b, 0) Then RaiseNumber 55
    a = OnePath(Source, 75)
    If FileIsOpen(a, 1) Then RaiseNumber 55
    buf = MemAlloc(PIECE)
    e = SysFileOpen(a, 1, 2, False, h1, dev)
    If e = 0 Then
        If dev Then e = -1 Else e = SysFileOpen(b, 2, 3, True, h2, dev)
        If e = 0 Then
            If Not dev Then e = SysFileSetSize(h2, 0): m = at
            Do While e = 0
                e = SysFileRead(h1, at, buf, PIECE, n)
                If e <> 0 Or n = 0 Then Exit Do
                If dev Then m = -1 Else m = at
                e = SysFileWrite(h2, m, buf, n, m)
                at = at + n
            Loop
            If e = 0 And Not dev Then SysFileStamp h1, h2
            n = SysFileClose(h2)
            If e = 0 Then e = n
        End If
        n = SysFileClose(h1)
    End If
    MemFree buf
    If e = -1 Then RaiseNumber 5
    If e <> 0 Then RaiseNumber OsError(e)
End Sub

' ---------------------------------------------------------------- folders

' The first file or folder that a path or a pattern names; Dir without arguments gives the next one.
Public Function Dir(Optional PathName As Variant, Optional ByVal Attributes As VbFileAttribute = vbNormal) As String
    Dim p As String
    If IsMissing(PathName) Then Dir = DirNext(): Exit Function
    If IsNull(PathName) Then RaiseNumber 13
    p = PathName
    If (Attributes And Not 63) <> 0 Then RaiseNumber 5
    If Attributes = vbVolume Then Dir = DirLabel(p) Else Dir = DirFirst(p, Attributes)
End Function

Public Sub MkDir(Path As String)
    Dim p As String
    If Path = "" Then RaiseNumber 76
    p = SysFullPath(Path)
    If p = "" Then RaiseNumber 76
    FolderError SysFolderMake(p)
End Sub

Public Sub RmDir(Path As String)
    Dim p As String
    If Path = "" Then RaiseNumber 76
    p = SysFullPath(Path)
    If p = "" Then RaiseNumber 76
    FolderError SysFolderRemove(p)
End Sub

' The folder becomes the current one of its drive.
Public Sub ChDir(Path As String)
    Dim p As String
    If Path = "" Then RaiseNumber 76
    p = SysFullPath(Path)
    If p = "" Then RaiseNumber 76
    FolderError SysFolderSet(p)
End Sub

Private Sub FolderError(ByVal Code As Long)
    Select Case Code
    Case 0
    Case 5, 32, 80, 145, 183: RaiseNumber 75
    Case Else: RaiseNumber 76
    End Select
End Sub

Public Sub ChDrive(Drive As String)
    If Drive = "" Then Exit Sub
    DriveError SysDriveSet(Drive)
End Sub

' The current folder, or that of another drive.
Public Function CurDir(Optional Drive As String = "") As String
    Dim p As String
    DriveError SysFolderGet(Drive, p)
    CurDir = p
End Function

Private Sub DriveError(ByVal Code As Long)
    If Code = 5 Then RaiseNumber 5
    If Code <> 0 Then RaiseNumber 68
End Sub
