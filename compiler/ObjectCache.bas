Attribute VB_Name = "ObjectCache"
' The object files clang made before, for the next time the same module is compiled (compiler/DESIGN.md "Object files kept"). What is the
' same: the LLVM text, clang's options and clang itself. Nothing depends on it: when anything fails here, clang simply runs.
'
' There is a folder for each day. A file used again moves into the folder of today; folders older than three days are deleted.
Option Explicit

#If UBE Then
Private Const KEEP_DAYS As Long = 3

Private mRoot As String             ' with a separator at the end; "" when nothing is kept
Private mToday As Long              ' the day's number, also the name of its folder
Private mTool As String             ' which clang this is

' Clang is the command that starts it, perhaps in quotes. (On one thread, before the jobs.)
Public Sub CacheStart(ByVal Clang As String)
    Dim root As String, k As String, old As String, n As Long, all As String, names() As String
    On Error GoTo Without
    mRoot = ""
    mTool = ToolStamp(Clang)
    If mTool = "" Then Exit Sub
    If PathSeparator() = "/" Then
        ' (not in /tmp, where another user could put files in our way)
        root = EnvVar("XDG_CACHE_HOME")
        If root = "" And EnvVar("HOME") <> "" Then root = EnvVar("HOME") & "/.cache"
    Else
        root = EnvVar("TEMP")
    End If
    If root = "" Then Exit Sub
    MakeFolder root
    root = root & PathSeparator() & "ube-objects"
    MakeFolder root
    root = root & PathSeparator()
    mToday = CLng(Int(Now))
    k = root & CStr(mToday)
    If Not FolderExists(k) Then
        MakeFolder k
        old = Dir$(root & "*", vbDirectory)
        Do While old <> ""
            all = all & old & "|"
            old = Dir$()
        Loop
        names = Split(all, "|")
        For n = 0 To UBound(names)
            If names(n) Like "#####" Then If CLng(names(n)) < mToday - KEEP_DAYS Then RemoveFolder root & names(n)
        Next
    End If
    mRoot = root
Without:
End Sub

' Its file's size and time; "" when it is not found.
Private Function ToolStamp(ByVal Clang As String) As String
    Dim p As String, dirs() As String, i As Long
    p = Replace(Clang, """", "")
    If InStr(p, PathSeparator()) = 0 Then
        dirs = Split(EnvVar("PATH"), IIf(PathSeparator() = "/", ":", ";"))
        If PathSeparator() <> "/" Then p = p & ".exe"
        For i = 0 To UBound(dirs)
            If dirs(i) <> "" Then If FileExists(dirs(i) & PathSeparator() & p) Then p = dirs(i) & PathSeparator() & p: Exit For
        Next
        If i > UBound(dirs) Then Exit Function
    End If
    ToolStamp = p & "|" & FileLen(p) & "|" & CDbl(FileDateTime(p))
End Function

' The name under which the object file of LlFile is kept, compiled by Cmd; "" when nothing is kept.
Public Function CacheName(ByVal LlFile As String, ByVal Cmd As String) As String
    Dim b() As Byte, n As Long, i As Long, h(0 To 3) As LongLong, folder As String
    If mRoot = "" Then Exit Function
    On Error GoTo Without
    h(0) = 1: h(1) = 2: h(2) = 3: h(3) = 4
    folder = Left$(LlFile, InStrRev(LlFile, PathSeparator()))
    b = mTool & "|" & Replace(Cmd, folder, "") & String$(4, "|")
    AddUp b, UBound(b) - 2, h
    n = ReadBytesFile(LlFile, b)
    ReDim Preserve b(0 To n + 3)
    For i = n To n + 3
        b(i) = 0
    Next
    AddUp b, n, h
    CacheName = Hex$(h(0) * 2147483648^ + h(1)) & "-" & Hex$(h(2) * 2147483648^ + h(3))
Without:
End Function

' Four checksums side by side, each the rest of a division by its own prime number below 2^31. B has at least 3 bytes after the N that count.
Private Sub AddUp(ByRef B() As Byte, ByVal N As Long, ByRef H() As LongLong)
    Dim i As Long, w As LongLong, h0 As LongLong, h1 As LongLong, h2 As LongLong, h3 As LongLong
    h0 = H(0): h1 = H(1): h2 = H(2): h3 = H(3)
    For i = 0 To N - 1 Step 4
        w = B(i) + B(i + 1) * 256& + B(i + 2) * 65536 + B(i + 3) * 16777216^
        h0 = (h0 * 1103515245 + w) Mod 2147483647
        h1 = (h1 * 1664525177 + w) Mod 2147483629
        h2 = (h2 * 1812433253 + w) Mod 2147483587
        h3 = (h3 * 1220703125 + w) Mod 2147483579
    Next
    H(0) = (h0 * 1103515245 + N) Mod 2147483647: H(1) = (h1 * 1664525177 + N) Mod 2147483629
    H(2) = (h2 * 1812433253 + N) Mod 2147483587: H(3) = (h3 * 1220703125 + N) Mod 2147483579
End Sub

' Puts the kept file at ObjFile. False when there is none.
Public Function CacheTake(ByVal Entry As String, ByVal ObjFile As String) As Boolean
    Dim d As Long, p As String, b() As Byte, n As Long
    If Entry = "" Then Exit Function
    On Error GoTo Without
    For d = mToday To mToday - KEEP_DAYS Step -1
        p = Place(d) & Entry
        If FileExists(p) Then Exit For
    Next
    If d < mToday - KEEP_DAYS Then Exit Function
    n = ReadBytesFile(p, b)
    If n < 64 Then Exit Function
    If b(0) = 0 Then Exit Function               ' (a file the system lost the contents of)
    WriteBytesFile ObjFile, b, n
    CacheTake = True
    If d < mToday Then Name p As Place(mToday) & Entry
Without:
End Function

' Keeps ObjFile. Another compiler may do the same now, so the file gets its name when it is complete.
Public Sub CacheGive(ByVal Entry As String, ByVal ObjFile As String)
    Dim b() As Byte, n As Long, t As String
    If Entry = "" Then Exit Sub
    On Error GoTo Without
    t = Place(mToday) & Entry & "." & ProcessId()
    n = ReadBytesFile(ObjFile, b)
    WriteBytesFile t, b, n
    Name t As Place(mToday) & Entry
    Exit Sub
Without:
    On Error Resume Next
    Kill t
End Sub

Private Function Place(ByVal Number As Long) As String
    Place = mRoot & CStr(Number) & PathSeparator()
End Function
#End If
