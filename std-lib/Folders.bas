Attribute VB_Name = "Folders"
' Paths for FileSystem, the Name statement, and names of files that match a pattern, for Dir and Kill (vb6-lang/13-files.md "Dir").
Option Explicit


' The whole path for a function that takes one file. "": error Missing.
Public Function OnePath(ByRef Path As String, ByVal Missing As Long) As String
    If Path = "" Then RaiseNumber Missing
    If HasWildcard(Path) Then RaiseNumber 52
    OnePath = SysFullPath(Path)
    If OnePath = "" Then RaiseNumber 76
End Function

' Name OldPath As NewPath (the compiler's call).
Public Sub FileRename(OldPath As String, NewPath As String)
    Dim p As String, e As Long
    p = OnePath(OldPath, 53)
    If FileIsOpen(p, 0) Then RaiseNumber 55
    If FileIsOpen(OnePath(NewPath, 53), 0) Then RaiseNumber 55
    e = SysFileMove(p, NewPath)
    Select Case e
    Case 0
    Case 2, 3, 53: RaiseNumber 53
    Case 5, 32: RaiseNumber 75
    Case 80, 183: RaiseNumber 58
    Case 17: RaiseNumber 74
    Case Else: RaiseNumber 5
    End Select
End Sub

' ---------------------------------------------------------------- patterns

' The pattern the way Windows reads it. Characters stand for its own marks: Chr(1) is a "*" that does not go past the last point of
' the name, Chr(2) a "?" that is also nothing before a point and at the end, Chr(3) a point that is also nothing at the end.
Private Function Prepared(ByVal Pattern As String) As String
    Dim k As LongLong, c As String, nx As String
    Pattern = UCase$(Pattern)
    If Pattern = "*.*" Then Prepared = "*": Exit Function
    If Right$(Pattern, 1) = "." And Pattern <> "." And Pattern <> ".." Then
        Do While Right$(Pattern, 1) = "."
            Pattern = Left$(Pattern, Len(Pattern) - 1)
        Loop
        If Right$(Pattern, 1) = "*" Then Pattern = Left$(Pattern, Len(Pattern) - 1) & ChrW$(1)
    End If
    For k = 1 To Len(Pattern)
        c = Mid$(Pattern, k, 1)
        nx = Mid$(Pattern, k + 1, 1)
        If c = "?" Then
            c = ChrW$(2)
        ElseIf c = "*" And nx = "." Then
            c = ChrW$(1)
        ElseIf c = "." And (nx = "?" Or nx = "*") Then
            c = ChrW$(3)
        End If
        Prepared = Prepared & c
    Next
End Function

' Whether the name (in capitals) matches the prepared pattern. On(k): the first k - 1 characters of the pattern match the name so far.
Private Function Matches(ByRef Name As String, ByRef Pattern As String) As Boolean
    Dim on1() As Boolean, k As LongLong, i As LongLong, n As LongLong, c As Long, p As Long, last As LongLong, nx() As Boolean, lp As LongLong
    n = Len(Pattern)
    ReDim on1(1 To n + 1)
    ReDim nx(1 To n + 1)
    last = InStrRev(Name, ".")
    lp = StrPtr(Pattern) - 2
    on1(1) = True
    For i = 1 To Len(Name) + 1
        If i <= Len(Name) Then c = AscW(Mid$(Name, i, 1)) Else c = -1
        ' what may stand for nothing here
        For k = 1 To n
            If on1(k) Then
                p = MemInteger(lp + k * 2)
                If p = 42 Or p = 1 Then on1(k + 1) = True
                If p = 2 And (c = 46 Or c = -1) Then on1(k + 1) = True
                If p = 3 And c = -1 Then on1(k + 1) = True
            End If
        Next
        If c = -1 Then Exit For
        If c > 32767 Then c = c - 65536
        For k = 1 To n + 1
            nx(k) = False
        Next
        For k = 1 To n
            If on1(k) Then
                p = MemInteger(lp + k * 2)
                If p = 42 Or (p = 1 And i <> last) Then
                    nx(k) = True
                ElseIf p = 1 Then
                ElseIf p = 2 Then
                    If c <> 46 Then nx(k + 1) = True
                ElseIf p = 3 Then
                    If c = 46 Then nx(k + 1) = True
                ElseIf p = c Then
                    nx(k + 1) = True
                End If
            End If
        Next
        For k = 1 To n + 1
            on1(k) = nx(k)
        Next
    Next
    Matches = on1(n + 1)
End Function

' The files that Path (with or without a pattern) names, in the order of their capitals, and the folder they are in. Attributes:
' hidden (2), system (4) files and folders (16) are given only when it has their bit. The result is how many; Code is an error of VB6.
Public Function FolderNames(ByVal Path As String, ByVal Attributes As Long, ByRef Folder As String, ByRef Names() As String, _
    ByRef Code As Long) As LongLong
    Dim i As LongLong, pat As String, list As LongLong, nm As String, a As Long, n As LongLong, up() As String, full As String
    Code = 0
    i = InStrRev(Path, "\")
    If InStrRev(Path, "/") > i Then i = InStrRev(Path, "/")
    If i = 0 And Mid$(Path, 2, 1) = ":" Then i = 2
    Folder = Left$(Path, i)
    pat = Mid$(Path, i + 1)
    If HasWildcard(Folder) Then Code = 52: Exit Function
    If pat = "" Then pat = "*"
    If Folder = "" Then full = SysFullPath(".") Else full = SysFullPath(Folder)
    If full = "" Then Exit Function
    If Right$(full, 1) <> SysPathMark() Then full = full & SysPathMark()
    Folder = full
    Attributes = Not Attributes And 22
    ReDim Names(0 To 0)
    If InStr(1, pat, "*") = 0 And InStr(1, pat, "?") = 0 Then
        ' one name
        full = SysFullPath(Folder & pat)
        If pat <> "." And pat <> ".." Then
            If SysPathName(full, nm, a) Then
                If (a And Attributes) = 0 Then Names(0) = nm: FolderNames = 1
                Exit Function
            End If
            If Right$(pat, 1) <> "." Then Exit Function
        End If
    End If
    pat = Prepared(pat)
    If SysListStart(Folder, list) <> 0 Then Exit Function
    On Error GoTo Failed
    ReDim up(0 To 0)
    Do While SysListNext(list, nm, a)
        If (a And Attributes) = 0 Then
            full = UCase$(nm)
            If pat <> "*" Then
                If Not Matches(full, pat) Then full = ""
            End If
            If full <> "" Then
                If n > UBound(Names) Then
                    ReDim Preserve Names(0 To n * 2)
                    ReDim Preserve up(0 To n * 2)
                End If
                Names(n) = nm
                up(n) = full
                n = n + 1
            End If
        End If
    Loop
    SysListEnd list
    On Error GoTo 0
    SortNames Names, up, n
    FolderNames = n
    Exit Function
Failed:
    SysListEnd list
    RaisePending
End Function

' Sorts the N names by their capitals Up (a merge sort: names mostly come sorted already, and then it only looks).
Private Sub SortNames(ByRef Names() As String, ByRef Up() As String, ByVal N As LongLong)
    Dim w As LongLong, a As LongLong, b As LongLong, k As LongLong, e1 As LongLong, e2 As LongLong, x() As String, y() As String, s As LongLong
    Dim pick As Boolean
    For k = 1 To N - 1
        If StrCompare(StrPtr(Up(k - 1)), StrPtr(Up(k))) > 0 Then Exit For
    Next
    If k >= N Then Exit Sub
    ReDim x(0 To N - 1)
    ReDim y(0 To N - 1)
    w = 1
    Do While w < N
        s = 0
        k = 0
        Do While s < N
            a = s
            e1 = s + w
            If e1 > N Then e1 = N
            b = e1
            e2 = e1 + w
            If e2 > N Then e2 = N
            Do While a < e1 Or b < e2
                If a >= e1 Then
                    pick = False
                ElseIf b >= e2 Then
                    pick = True
                Else
                    pick = (StrCompare(StrPtr(Up(a)), StrPtr(Up(b))) <= 0)
                End If
                If pick Then
                    x(k) = Names(a): y(k) = Up(a): a = a + 1
                Else
                    x(k) = Names(b): y(k) = Up(b): b = b + 1
                End If
                k = k + 1
            Loop
            s = e2
        Loop
        For k = 0 To N - 1
            Names(k) = x(k)
            Up(k) = y(k)
        Next
        w = w * 2
    Loop
End Sub

' ---------------------------------------------------------------- DirListBox and FileListBox

' The folder that Given names for a control that shows the folder Base: also a drive, with the label that a DriveListBox shows after it.
' Error 76 when there is none. It is written as given.
Public Function FolderFrom(ByVal Base As String, ByVal Given As String) As String
    Dim i As LongLong, a As Long, n As LongLong, m As String, s As String
    m = SysPathMark()
    i = InStr(Given, " [")
    If i > 0 Then Given = Left$(Given, i - 1)
    If Given = "" Or HasWildcard(Given) Then RaiseNumber 76
    s = Left$(Given, 1)
    If m = "\" And Mid$(Given, 2, 1) = ":" Then
        FolderFrom = SysFullPath(Given)
        If FolderFrom <> "" Then FolderFrom = s & Mid$(FolderFrom, 2)
    ElseIf m = "\" And Left$(Given, 2) = "\" Then
        FolderFrom = SysFullPath(Given)
    ElseIf s = "\" Or s = "/" Then
        If m = "/" Then FolderFrom = SysFullPath(Given) Else FolderFrom = SysFullPath(RootOf(Base) & Mid$(Given, 2))
    Else
        FolderFrom = SysFullPath(Base & m & Given)
    End If
    If FolderFrom = "" Then RaiseNumber 76
    If SysPathInfo(FolderFrom, a, n, 0) <> 0 Then RaiseNumber 76
    If (a And 16) = 0 Then RaiseNumber 76
    If Right$(FolderFrom, 1) = m And Len(FolderFrom) > Len(RootOf(FolderFrom)) Then FolderFrom = Left$(FolderFrom, Len(FolderFrom) - 1)
End Function

' The part of a whole path that has no folder above it: C:\, \server\share\, /.
Public Function RootOf(ByVal Path As String) As String
    Dim i As LongLong
    If SysPathMark() = "/" Then RootOf = "/": Exit Function
    If Left$(Path, 2) <> "\" Then RootOf = Left$(Path, 2) & "\": Exit Function
    i = InStr(3, Path, "\")
    If i > 0 Then i = InStr(i + 1, Path, "\")
    If i > 0 Then RootOf = Left$(Path, i) Else RootOf = Path & "\"
End Function

' The folders in Folder that are not hidden, in the order of a sorted list; the result is how many.
Public Function SubFolders(ByVal Folder As String, ByRef Names() As String) As Long
    Dim list As LongLong, nm As String, a As Long, n As Long
    ReDim Names(0 To 15)
    If Right$(Folder, 1) <> SysPathMark() Then Folder = Folder & SysPathMark()
    If SysListStart(Folder, list) <> 0 Then Exit Function
    On Error GoTo Failed
    Do While SysListNext(list, nm, a)
        If (a And 18) = 16 And nm <> "." And nm <> ".." Then
            If n > UBound(Names) Then ReDim Preserve Names(0 To n * 2)
            Names(n) = nm
            n = n + 1
        End If
    Loop
    SysListEnd list
    On Error GoTo 0
    SortTexts Names, n
    SubFolders = n
    Exit Function
Failed:
    SysListEnd list
    RaisePending
End Function

' Sorts the first N texts as a sorted list does (a merge sort).
Private Sub SortTexts(ByRef T() As String, ByVal N As Long)
    Dim w As Long, s As Long, a As Long, b As Long, k As Long, e1 As Long, e2 As Long, x() As String, pick As Boolean
    If N < 2 Then Exit Sub
    ReDim x(0 To N - 1)
    w = 1
    Do While w < N
        For s = 0 To N - 1 Step 2 * w
            a = s: e1 = s + w: If e1 > N Then e1 = N
            b = e1: e2 = e1 + w: If e2 > N Then e2 = N
            For k = s To e2 - 1
                If a >= e1 Then
                    pick = False
                ElseIf b >= e2 Then
                    pick = True
                Else
                    pick = StrComp(T(a), T(b), vbTextCompare) <= 0
                End If
                If pick Then x(k) = T(a): a = a + 1 Else x(k) = T(b): b = b + 1
            Next
        Next
        For k = 0 To N - 1
            T(k) = x(k)
        Next
        w = w * 2
    Loop
End Sub

' The files in Folder that one of the Patterns (with ; between them) matches. Kinds: 1 ordinary ones, 2 read-only, 4 archive, 8 hidden,
' 16 system (vb6-lang/22-controls-b.md "Attribute filters"). The result is how many.
Public Function FolderFiles(ByVal Folder As String, ByVal Patterns As String, ByVal Kinds As Long, ByRef Names() As String) As Long
    Dim list As LongLong, nm As String, a As Long, n As Long, p() As String, i As Long, up As String
    ReDim Names(0 To 63)
    p = Split(Patterns, ";")
    For i = 0 To UBound(p)
        p(i) = Prepared(Trim$(p(i)))
    Next
    If Right$(Folder, 1) <> SysPathMark() Then Folder = Folder & SysPathMark()
    If SysListStart(Folder, list) <> 0 Then Exit Function
    On Error GoTo Failed
    Do While SysListNext(list, nm, a)
        If (a And 16) = 0 Then
            If KindFits(a, Kinds) Then
                up = UCase$(nm)
                For i = 0 To UBound(p)
                    If Matches(up, p(i)) Then
                        If n > UBound(Names) Then ReDim Preserve Names(0 To n * 2)
                        Names(n) = nm
                        n = n + 1
                        Exit For
                    End If
                Next
            End If
        End If
    Loop
    SysListEnd list
    FolderFiles = n
    Exit Function
Failed:
    SysListEnd list
    RaisePending
End Function

Private Function KindFits(ByVal Attributes As Long, ByVal Kinds As Long) As Boolean
    If (Attributes And 2) <> 0 And (Kinds And 8) = 0 Then Exit Function
    If (Attributes And 4) <> 0 And (Kinds And 16) = 0 Then Exit Function
    If (Kinds And 1) <> 0 Or (Attributes And 6) <> 0 Then KindFits = True: Exit Function
    If (Attributes And 1) <> 0 And (Kinds And 2) <> 0 Then KindFits = True: Exit Function
    KindFits = (Attributes And 32) <> 0 And (Kinds And 4) <> 0
End Function

' ---------------------------------------------------------------- Dir

' The first name for Dir(Path, Attributes); the others wait for DirNext.
Public Function DirFirst(ByVal Path As String, ByVal Attributes As Long) As String
    Dim f As String, names() As String, n As LongLong, e As Long, k As LongLong, s As String
    DirForget
    n = FolderNames(Path, Attributes, f, names, e)
    If e <> 0 Then RaiseNumber e
    If n = 0 Then Exit Function
    DirFirst = names(0)
    If n > 1 Then
        ReDim Preserve names(0 To n - 1)
        names(0) = ""
        s = Join(names, ChrW$(0)) & ChrW$(0)
    Else
        s = ChrW$(0)
    End If
    MemLongLong(ThreadBlock + TB_DIRLIST) = StrCopy(StrPtr(s))
    MemLongLong(ThreadBlock + TB_DIRAT) = 1
End Function

' The label of the disk (Dir(Path, vbVolume)); the next Dir() gives "".
Public Function DirLabel(ByVal Path As String) As String
    DirForget
    If Path = "" Then Path = "."
    DirLabel = SysVolumeLabel(SysFullPath(Path))
    If DirLabel = "" Then Exit Function
    MemLongLong(ThreadBlock + TB_DIRLIST) = StrCopy(StrPtr(ChrW$(0)))
    MemLongLong(ThreadBlock + TB_DIRAT) = 1
End Function

' Dir(): "" once after the last name, then error 5.
Public Function DirNext() As String
    Dim s As LongLong, at As LongLong, n As LongLong, k As LongLong, r As LongLong
    s = MemLongLong(ThreadBlock + TB_DIRLIST)
    If s = 0 Then RaiseNumber 5
    n = StrLenB(s) \ 2
    at = MemLongLong(ThreadBlock + TB_DIRAT)
    If at >= n Then DirForget: Exit Function
    k = at
    Do While MemInteger(s + k * 2) <> 0
        k = k + 1
    Loop
    r = StrAlloc((k - at) * 2)
    MemCopy r, s + at * 2, (k - at) * 2
    MemLongLong(ThreadBlock + TB_DIRAT) = k + 1
    DirNext = StrTake(r)
End Function

Private Sub DirForget()
    Dim s As LongLong
    s = MemLongLong(ThreadBlock + TB_DIRLIST)
    MemLongLong(ThreadBlock + TB_DIRLIST) = 0
    StrFree s
End Sub
