Attribute VB_Name = "IdeFiles"
' Files as the IDE needs them: their encoding is kept, and saving cannot lose what was there (ide/DESIGN.md "Texts").
Option Explicit

Private mMadePath() As String         ' files beside a project that are noted (NoteMade), from 1
Private mMadeCount As Long

Private Const NEW_ENDING As String = ".ube-new"

Public Const ENC_ANSI As Long = 0
Public Const ENC_UTF8 As Long = 1
Public Const ENC_MARKED As Long = 2           ' UTF-8 with its mark at the start
Public Const UNREAD_FILE As String = " cannot be read now. Another program may have changed it, so it is not written over."

Public ProgramIsOn As Boolean                 ' a program that the IDE started runs or is stopped: a text read now is what it was made from

#If Linux Then
Private Declare Function CRename Lib "libc.so.6" Alias "rename" (ByVal OldPath As LongPtr, ByVal NewPath As LongPtr) As Long
Private Declare Function CStat Lib "libc.so.6" Alias "stat" (ByVal Path As LongPtr, ByVal Buffer As LongPtr) As Long
Private Declare Function CChmod Lib "libc.so.6" Alias "chmod" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function CAccess Lib "libc.so.6" Alias "access" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function CRealpath Lib "libc.so.6" Alias "realpath" (ByVal Path As LongPtr, ByVal Buffer As LongPtr) As LongPtr
Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long) As Long
Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal File As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal File As Long) As Long
Private Declare Function CKill Lib "libc.so.6" Alias "kill" (ByVal Pid As Long, ByVal Signal As Long) As Long
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XGetInputFocus Lib "libX11.so.6" (ByVal Display As LongPtr, Window As LongPtr, Revert As Long) As Long
Private mDisplay As LongPtr
#Else
Private Declare Function ReplaceFileW Lib "kernel32" (ByVal Replaced As LongPtr, ByVal Replacement As LongPtr, ByVal Backup As LongPtr, _
    ByVal Flags As Long, ByVal Exclude As LongPtr, ByVal Reserved As LongPtr) As Long
Private Declare Function MoveFileExW Lib "kernel32" (ByVal OldPath As LongPtr, ByVal NewPath As LongPtr, ByVal Flags As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function GetProcessTimes Lib "kernel32" (ByVal Process As LongPtr, ByVal Created As LongPtr, ByVal Ended As LongPtr, ByVal Kernel As LongPtr, ByVal User As LongPtr) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function AllowSetForegroundWindow Lib "user32" (ByVal dwProcessId As Long) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef ProcessId As Long) As Long
#End If

' ---------------------------------------------------------------- text and bytes

' The text of Bytes(0 to Count - 1), and its encoding.
Public Function DecodeText(ByRef Bytes() As Byte, ByVal Count As Long, ByRef Encoding As Long) As String
    Dim wide() As Byte, i As Long, n As Long, c As Long, first As Long, plain As Boolean, raw() As Byte, k As Long
    Encoding = ENC_ANSI
    If Count = 0 Then Exit Function
    If Count >= 3 Then If Bytes(0) = &HEF And Bytes(1) = &HBB And Bytes(2) = &HBF Then first = 3
    ReDim wide(0 To 2 * Count + 1)
    plain = True
    i = first
    Do While i < Count
        c = Bytes(i)
        If c < &H80 Then
            i = i + 1
        Else
            plain = False
            If c >= &HC2 And c <= &HDF Then
                k = 1: c = c And &H1F
            ElseIf c >= &HE0 And c <= &HEF Then
                k = 2: c = c And &HF
            ElseIf c >= &HF0 And c <= &HF4 Then
                k = 3: c = c And 7
            Else
                GoTo Ansi
            End If
            If i + k >= Count + 0 And i + k > Count - 1 Then GoTo Ansi
            i = i + 1
            Do While k > 0
                If (Bytes(i) And &HC0) <> &H80 Then GoTo Ansi
                c = c * 64 + (Bytes(i) And &H3F)
                i = i + 1
                k = k - 1
            Loop
            If c >= &H10000 Then
                c = c - &H10000
                k = &HD800& + c \ 1024
                wide(n) = k And 255: wide(n + 1) = k \ 256
                n = n + 2
                c = &HDC00& + (c And 1023)
                k = 0
            End If
        End If
        wide(n) = c And 255: wide(n + 1) = c \ 256
        n = n + 2
    Loop
    If first > 0 Then Encoding = ENC_MARKED Else If Not plain Then Encoding = ENC_UTF8
    If n = 0 Then Exit Function
    ReDim Preserve wide(0 To n - 1)
    DecodeText = wide
    Exit Function
Ansi:
    Encoding = ENC_ANSI
    ReDim raw(0 To Count - 1)
    For i = 0 To Count - 1
        raw(i) = Bytes(i)
    Next
    DecodeText = StrConv(raw, vbUnicode)
End Function

' The bytes of a text. A text that ENC_ANSI cannot hold becomes ENC_UTF8. Returns their number.
Public Function EncodeText(ByVal Text As String, ByRef Encoding As Long, ByRef Bytes() As Byte) As Long
    Dim wide() As Byte, i As Long, n As Long, c As Long, k As Long, plain As Boolean, size As Long
    size = Len(Text)
    If size = 0 And Encoding <> ENC_MARKED Then ReDim Bytes(0 To 0): Exit Function
    If Encoding = ENC_ANSI Then
        Bytes = StrConv(Text, vbFromUnicode)
        If StrConv(Bytes, vbUnicode) = Text Then
            ' (what can be read as UTF-8 by accident must be written as that)
            EncodeText = UBound(Bytes) + 1
            DecodeText Bytes, EncodeText, k
            If k = ENC_ANSI Then Exit Function
        End If
        Encoding = ENC_UTF8
    End If
    ReDim Bytes(0 To 3 * size + 3)
    If Encoding = ENC_MARKED Then Bytes(0) = &HEF: Bytes(1) = &HBB: Bytes(2) = &HBF: n = 3
    wide = Text
    Do While i < size
        c = wide(2 * i) + 256& * wide(2 * i + 1)
        i = i + 1
        If c < &H80 Then
            Bytes(n) = c: n = n + 1
        ElseIf c < &H800 Then
            Bytes(n) = &HC0 Or (c \ 64): Bytes(n + 1) = &H80 Or (c And 63): n = n + 2
        Else
            If c >= &HD800& And c < &HDC00& And i < size Then
                k = wide(2 * i) + 256& * wide(2 * i + 1)
                If k >= &HDC00& And k <= &HDFFF& Then
                    c = &H10000 + (c - &HD800&) * 1024 + (k - &HDC00&)
                    i = i + 1
                    Bytes(n) = &HF0 Or (c \ 262144): Bytes(n + 1) = &H80 Or ((c \ 4096) And 63): Bytes(n + 2) = &H80 Or ((c \ 64) And 63): Bytes(n + 3) = &H80 Or (c And 63)
                    n = n + 4
                    c = -1
                End If
            End If
            If c >= 0 Then Bytes(n) = &HE0 Or (c \ 4096): Bytes(n + 1) = &H80 Or ((c \ 64) And 63): Bytes(n + 2) = &H80 Or (c And 63): n = n + 3
        End If
    Loop
    EncodeText = n
End Function

Public Function LoadText(ByVal Path As String, ByRef Encoding As Long) As String
    Dim b() As Byte, n As Long
    n = ReadBytesFile(Path, b)
    LoadText = DecodeText(b, n, Encoding)
End Function

' ---------------------------------------------------------------- saving

' Writes the text as the file Path: a new file beside it, read back, takes its place. "" or why it could not be.
Public Function SaveText(ByVal Path As String, ByVal Text As String, ByRef Encoding As Long) As String
    Dim b() As Byte, n As Long
    On Error GoTo Failed
    n = EncodeText(Text, Encoding, b)
    SaveText = SaveBytes(Path, b, n)
    Exit Function
Failed:
    SaveText = Path & " could not be saved: " & Err.Description
End Function

Public Function SaveBytes(ByVal Path As String, ByRef B() As Byte, ByVal N As Long) As String
    Dim target As String
    On Error GoTo Failed
    target = RealPath(Path)
    MustBeWritable target
    PutBeside target, B, N
    If Not PutInPlace(target & NEW_ENDING, target) Then Err.Raise 75
    FileStep
    Exit Function
Failed:
    SaveBytes = Path & " could not be saved: " & Err.Description
    DropBeside target
End Function

' Two files that belong together: both are written beside first, and when the second cannot take its place the first is put back. "" or why it could not be.
Public Function SavePair(ByVal Path1 As String, ByRef B1() As Byte, ByVal N1 As Long, ByVal Path2 As String, ByRef B2() As Byte, ByVal N2 As Long) As String
    Dim t1 As String, t2 As String, was() As Byte, wasSize As Long, hadOne As Boolean, isPut As Boolean, which As String, s As String
    On Error GoTo Failed
    which = Path1
    t1 = RealPath(Path1)
    hadOne = FileExists(t1)
    If hadOne Then wasSize = ReadBytesFile(t1, was)
    MustBeWritable t1
    which = Path2
    t2 = RealPath(Path2)
    MustBeWritable t2
    which = Path1
    PutBeside t1, B1, N1
    which = Path2
    PutBeside t2, B2, N2
    which = Path1
    If Not PutInPlace(t1 & NEW_ENDING, t1) Then Err.Raise 75
    isPut = True
    FileStep
    which = Path2
    If Not PutInPlace(t2 & NEW_ENDING, t2) Then Err.Raise 75
    FileStep
    Exit Function
Failed:
    SavePair = which & " could not be saved: " & Err.Description
    DropBeside t1: DropBeside t2
    If Not isPut Then Exit Function
    If hadOne Then
        s = SaveBytes(Path1, was, wasSize)
        If s <> "" Then SavePair = SavePair & vbCrLf & s
    Else
        On Error Resume Next
        Kill t1
    End If
End Function

' Writes the bytes as a new file beside Path and reads them back.
Private Sub PutBeside(ByVal Path As String, ByRef B() As Byte, ByVal N As Long)
    Dim was() As Byte, k As Long
    WriteBytesFile Path & NEW_ENDING, B, N
    If ReadBytesFile(Path & NEW_ENDING, was) <> N Then Err.Raise 57
    For k = 0 To N - 1
        If was(k) <> B(k) Then Err.Raise 57
    Next
    FileStep
End Sub

Private Sub DropBeside(ByVal Path As String)
    On Error Resume Next
    If Path <> "" Then If FileExists(Path & NEW_ENDING) Then Kill Path & NEW_ENDING
End Sub

' A text for the compiler or a recovery, as UTF-8: a file that nobody else has. An error when it cannot be written.
Public Sub WriteText(ByVal Path As String, ByVal Text As String)
    Dim b() As Byte, n As Long, enc As Long
    enc = ENC_UTF8
    n = EncodeText(Text, enc, b)
    WriteBytesFile Path, b, n
    FileStep
End Sub

' One file was written, renamed or deleted: tests/step11/ide/Safety.ube ends the process at each of them.
Public Sub FileStep()
#If FILE_STEPS Then
    StepDone
#End If
End Sub

#If Linux Then
Public Function CText(ByVal Text As String) As Byte()
    Dim b() As Byte, enc As Long, n As Long
    enc = ENC_UTF8
    n = EncodeText(Text, enc, b)
    ReDim Preserve b(0 To n)
    b(n) = 0
    CText = b
End Function

' (rename asks only for the right to the folder: a file that the user may not write is refused here, as Windows does)
Private Sub MustBeWritable(ByVal Path As String)
    Dim a() As Byte
    a = CText(Path)
    If FileExists(Path) Then If CAccess(VarPtr(a(0)), 2) <> 0 Then Err.Raise 75
End Sub

Private Function PutInPlace(ByVal Beside As String, ByVal Path As String) As Boolean
    Dim a() As Byte, b() As Byte, st(0 To 63) As Long, rc As Long
    a = CText(Beside): b = CText(Path)
    If CStat(VarPtr(b(0)), VarPtr(st(0))) = 0 Then rc = CChmod(VarPtr(a(0)), st(6) And &HFFF)
    PutInPlace = (CRename(VarPtr(a(0)), VarPtr(b(0))) = 0)
End Function

' (a link stays one: the file it leads to is written)
Private Function RealPath(ByVal Path As String) As String
    Dim a() As Byte, r(0 To 4096) As Byte, n As Long, enc As Long
    RealPath = Path
    a = CText(Path)
    If CRealpath(VarPtr(a(0)), VarPtr(r(0))) = 0 Then Exit Function
    Do While r(n) <> 0
        n = n + 1
    Loop
    RealPath = DecodeText(r, n, enc)
End Function

Public Function IsProcessThere(ByVal Id As Long) As Boolean
    IsProcessThere = (CKill(Id, 0) = 0)
End Function

' When the process began, as a text that no other process with this number ever has; "": it cannot be told.
Public Function ProcessBirth(ByVal Id As Long) As String
    Dim t As String, w() As String, b(0 To 4095) As Byte, n As Long
    On Error GoTo None
    n = ReadSmall("/proc/" & Id & "/stat", b)
    t = DecodeText(b, n, 0)
    ' (the name of the program is in brackets, whatever it has; the 20th value behind it is the start, since the system's)
    w = Split(Trim$(Mid$(t, InStrRev(t, ")") + 1)), " ")
    n = ReadSmall("/proc/sys/kernel/random/boot_id", b)
    ProcessBirth = w(19) & "." & Left$(DecodeText(b, n, 0), 36)
None:
End Function

' (the files of /proc have no length)
Private Function ReadSmall(ByVal Path As String, ByRef Bytes() As Byte) As Long
    Dim a() As Byte, f As Long, rc As Long
    a = CText(Path)
    f = COpen(VarPtr(a(0)), 0)
    If f < 0 Then Err.Raise 53
    ReadSmall = CRead(f, VarPtr(Bytes(0)), 4095)
    rc = CClose(f)
    If ReadSmall <= 0 Then Err.Raise 57
End Function
#Else
Private Sub MustBeWritable(ByVal Path As String)
End Sub

Private Function PutInPlace(ByVal Beside As String, ByVal Path As String) As Boolean
    If FileExists(Path) Then If ReplaceFileW(StrPtr(Path), StrPtr(Beside), 0, 3, 0, 0) <> 0 Then PutInPlace = True: Exit Function
    PutInPlace = (MoveFileExW(StrPtr(Beside), StrPtr(Path), 11) <> 0)          ' replace, copy allowed, write through
End Function

Private Function RealPath(ByVal Path As String) As String
    RealPath = Path
End Function

Public Function IsProcessThere(ByVal Id As Long) As Boolean
    Dim h As LongPtr, rc As Long
    h = OpenProcess(&H100000, 0, Id)            ' SYNCHRONIZE
    If h = 0 Then Exit Function
    IsProcessThere = (WaitForSingleObject(h, 0) = 258)
    rc = CloseHandle(h)
End Function

' When the process began, as a text that no other process with this number ever has; "": it cannot be told.
Public Function ProcessBirth(ByVal Id As Long) As String
    Dim h As LongPtr, t(0 To 3) As LongLong, rc As Long
    h = OpenProcess(&H1000, 0, Id)              ' PROCESS_QUERY_LIMITED_INFORMATION
    If h = 0 Then Exit Function
    If GetProcessTimes(h, VarPtr(t(0)), VarPtr(t(1)), VarPtr(t(2)), VarPtr(t(3))) <> 0 Then ProcessBirth = CStr(t(0))
    rc = CloseHandle(h)
End Function
#End If

' The bytes of the file of a picture, a letter for each; "": it is an empty one.
Public Function BytesOfPicture(ByVal Picture As StdPicture) As String
    Dim b() As Byte, k As Long, n As Long, f As String
    If Picture.Type < 1 Then Exit Function
    On Error GoTo None
    f = JoinPath(StateFolder(), "picture-" & ProcessId() & ".tmp")
    SavePicture Picture, f
    n = ReadBytesFile(f, b)
    BytesOfPicture = String$(n, 32)
    For k = 1 To n: Mid$(BytesOfPicture, k, 1) = ChrW$(b(k - 1)): Next
None:
    On Error Resume Next
    If f <> "" Then Kill f
End Function

' The picture of a file's bytes, a letter for each; Nothing: it cannot be read.
Public Function PictureFrom(ByVal Bytes As String) As StdPicture
    Dim b() As Byte, k As Long, f As String
    ReDim b(0 To Len(Bytes))
    For k = 1 To Len(Bytes): b(k - 1) = AscW(Mid$(Bytes, k, 1)): Next
    On Error GoTo None
    f = JoinPath(StateFolder(), "picture-" & ProcessId() & ".tmp")
    WriteBytesFile f, b, Len(Bytes)
    Set PictureFrom = LoadPicture(f)
None:
    On Error Resume Next
    If f <> "" Then Kill f
End Function

' The window that the process Id opens next may come to the front, though the IDE is there now.
Public Sub LetToFront(ByVal Id As Long)
#If Linux = 0 Then
    Dim rc As Long
    rc = AllowSetForegroundWindow(Id)
#End If
End Sub

' What a dialog of another program needs to know to stay over Window; 0: this system has no such thing.
Public Function OwnerFor(ByVal Window As LongPtr) As LongLong
#If Linux = 0 Then
    OwnerFor = Window
#End If
End Function

' Whether the user's keys go to a form of the IDE. (Screen.ActiveForm stays the same one when another program gets them, as in VB6; and Windows can keep
' another program's window in front while this one has a focus of its own.)
Public Function IsInFront() As Boolean
#If Linux Then
    Dim f As Form, w As LongPtr, how As Long, rc As Long
    If mDisplay = 0 Then mDisplay = XOpenDisplay(0)
    If mDisplay = 0 Then IsInFront = True: Exit Function
    rc = XGetInputFocus(mDisplay, w, how)
    For Each f In Forms
        If f.hWnd = w Then IsInFront = True: Exit Function
    Next
#Else
    Dim id As Long, rc As Long
    rc = GetWindowThreadProcessId(GetForegroundWindow(), id)
    IsInFront = (id = ProcessId())
#End If
End Function

' ---------------------------------------------------------------- paths

' The files beside forms that this IDE has written itself: no form takes them for ones that came back (FormBin.IsBack).
Public OwnWrites As Long
Private mOwnPath() As String
Private mOwnPrint() As String

Public Sub NoteOwn(ByVal Path As String, ByVal Print1 As String)
    OwnWrites = OwnWrites + 1
    ReDim Preserve mOwnPath(0 To OwnWrites): ReDim Preserve mOwnPrint(0 To OwnWrites)
    mOwnPath(OwnWrites) = FileKey(Path): mOwnPrint(OwnWrites) = Print1
End Sub

' What the IDE wrote into it last, when that was after the write number Since.
Public Function OwnPrint(ByVal Path As String, ByVal Since As Long) As String
    Dim k As Long
    For k = OwnWrites To Since + 1 Step -1
        If mOwnPath(k) = FileKey(Path) Then OwnPrint = mOwnPrint(k): Exit Function
    Next
End Function

' What two names of the same file have in common: on Windows capitals make no difference, on Linux they do.
Public Function FileKey(ByVal Path As String) As String
    If PathSeparator() = "\" Then FileKey = LCase$(Path) Else FileKey = Path
End Function

Public Function FolderPart(ByVal Path As String) As String
    Dim p As Long
    p = SlashIn(Path)
    If p > 1 Then FolderPart = Left$(Path, p - 1) Else If p = 1 Then FolderPart = Left$(Path, 1)
    If Len(FolderPart) = 2 And Right$(FolderPart, 1) = ":" Then FolderPart = FolderPart & "\"
End Function

Public Function FilePart(ByVal Path As String) As String
    FilePart = Mid$(Path, SlashIn(Path) + 1)
End Function

Private Function SlashIn(ByVal Path As String) As Long
    SlashIn = InStrRev(Path, "\")
    If InStrRev(Path, "/") > SlashIn Then SlashIn = InStrRev(Path, "/")
End Function

Public Function Extension(ByVal Path As String) As String
    Dim p As Long
    Path = FilePart(Path)
    p = InStrRev(Path, ".")
    If p > 0 Then Extension = LCase$(Mid$(Path, p + 1))
End Function

Public Function JoinPath(ByVal Folder As String, ByVal File As String) As String
    If Right$(Folder, 1) = PathSeparator() Then JoinPath = Folder & File Else JoinPath = Folder & PathSeparator() & File
End Function

' A path as a project file has it (with "\", from Folder), as one of this system, without ".." and ".".
Public Function FullPath(ByVal Folder As String, ByVal Written As String) As String
    Dim w() As String, k As Long, out As String, sep As String
    sep = PathSeparator()
    If sep = "/" Then Written = Replace(Written, "\", "/")
    If Not (Mid$(Written, 2, 1) = ":" Or Left$(Written, 1) = "\" Or Left$(Written, 1) = "/") Then Written = JoinPath(Folder, Written)
    If Left$(Written, 2) = "\\" Then FullPath = Written: Exit Function
    If sep = "\" Then Written = Replace(Written, "/", "\")
    w = Split(Written, sep)
    For k = 0 To UBound(w)
        If w(k) = ".." And InStr(out, sep) > 0 Then
            out = Left$(out, InStrRev(out, sep) - 1)
        ElseIf w(k) <> "." And (w(k) <> "" Or k = 0) Then
            out = out & IIf(k = 0, "", sep) & w(k)
        End If
    Next
    FullPath = out
End Function

' Path as a project file in Folder writes it.
Public Function WrittenPath(ByVal Folder As String, ByVal Path As String) As String
    Dim a() As String, b() As String, k As Long, j As Long, sep As String
    sep = PathSeparator()
    a = Split(Folder, sep): b = Split(Path, sep)
    Do While k <= UBound(a) And k < UBound(b)
        If sep = "\" Then
            If LCase$(a(k)) <> LCase$(b(k)) Then Exit Do
        ElseIf a(k) <> b(k) Then
            Exit Do
        End If
        k = k + 1
    Loop
    If k = 0 Or (k = 1 And sep = "/") Then WrittenPath = Path: Exit Function
    For j = k To UBound(a)
        If a(j) <> "" Then WrittenPath = WrittenPath & "..\"
    Next
    For j = k To UBound(b)
        WrittenPath = WrittenPath & b(j) & IIf(j < UBound(b), "\", "")
    Next
End Function

Public Function ProcessOfIde() As Long
    ProcessOfIde = ProcessId()
End Function

' The IDE's own folder for the user: recovery and settings files.
Public Function StateFolder() As String
    Dim base As String
#If Linux Then
    base = EnvVar("XDG_STATE_HOME")
    If base = "" Then
        base = JoinPath(EnvVar("HOME"), ".local")
        MakeFolder base
        base = JoinPath(base, "state")
    End If
    MakeFolder base
    StateFolder = JoinPath(base, "ube")
#Else
    base = EnvVar("LOCALAPPDATA")
    If base = "" Then base = EnvVar("TEMP")
    StateFolder = JoinPath(base, "UBE")
#End If
    MakeFolder StateFolder
End Function

' The compiler's folder for its work, from the messages it has written so far.
Public Function WorkOf(ByVal Messages As String) As String
    If Left$(Messages, 5) = "work " Then WorkOf = Mid$(Replace(Left$(Messages, InStr(Messages & vbLf, vbLf) - 1), vbCr, ""), 6)
End Function

' ---------------------------------------------------------------- files that stand in the project's folder while a program runs

' The IDE writes the file Path beside a project (Name.debug.exe) and deletes it later. A record in the StateFolder says so, for the case that this
' IDE is ended by force. IsMade: it is written now, and only this very file may be deleted.
Public Sub NoteMade(ByVal Path As String, ByVal IsMade As Boolean)
    Dim s As String, k As Long, enc As Long
    s = Path & vbLf
    If IsMade Then s = s & StampOf(Path)
    For k = 1 To mMadeCount
        If mMadePath(k) = Path Then Exit For
    Next
    If k > mMadeCount Then mMadeCount = k: ReDim Preserve mMadePath(0 To k): mMadePath(k) = Path
    enc = ENC_UTF8
    SaveText RecordOf(k), s, enc
End Sub

' Another IDE that is there has noted Path: two of them have the same project open.
Public Function IsMadeByOther(ByVal Path As String) As Boolean
    Dim f As String, w() As String, enc As Long, list As Collection, v As Variant
    On Error Resume Next
    Set list = New Collection
    f = Dir$(JoinPath(StateFolder(), "made-*.txt"))
    Do While f <> ""
        w = Split(f, "-")
        If UBound(w) = 2 Then If Val(w(1)) <> ProcessId() And IsProcessThere(Val(w(1))) Then list.Add f
        f = Dir$()
    Loop
    For Each v In list
        If FileKey(Split(LoadText(JoinPath(StateFolder(), CStr(v)), enc) & vbLf, vbLf)(0)) = FileKey(Path) Then IsMadeByOther = True
    Next
End Function

' It is deleted.
Public Sub ForgetMade(ByVal Path As String)
    Dim k As Long
    On Error Resume Next
    For k = 1 To mMadeCount
        If mMadePath(k) = Path Then If FileExists(RecordOf(k)) Then Kill RecordOf(k)
    Next
End Sub

Private Function RecordOf(ByVal K As Long) As String
    RecordOf = JoinPath(StateFolder(), "made-" & ProcessId() & "-" & K & ".txt")
End Function

Private Function StampOf(ByVal Path As String) As String
    On Error Resume Next
    StampOf = FileLen(Path) & "|" & Str$(CDbl(FileDateTime(Path)))
End Function

' Deletes the files that an IDE has noted that is gone. A file that is another one by now stays; of one that was being written when the IDE ended,
' the age must fit.
Private Sub SweepMade()
    Dim f As String, w() As String, list As Collection, k As Long, enc As Long, rows() As String, record As String, isOurs As Boolean
    On Error Resume Next
    Set list = New Collection
    f = Dir$(JoinPath(StateFolder(), "made-*.txt"))
    Do While f <> ""
        w = Split(f, "-")
        If UBound(w) = 2 Then If Val(w(1)) > 0 Then If Not IsProcessThere(Val(w(1))) Then list.Add f
        f = Dir$()
    Loop
    For k = 1 To list.Count
        record = JoinPath(StateFolder(), list(k))
        rows = Split(LoadText(record, enc) & vbLf & vbLf, vbLf)
        isOurs = False
        If FileExists(rows(0)) Then
            If rows(1) <> "" Then
                isOurs = (rows(1) = StampOf(rows(0)))
            Else
                isOurs = Abs(CDbl(FileDateTime(rows(0))) - CDbl(FileDateTime(record))) < 1 / 144
            End If
            If isOurs And InStr(FilePart(rows(0)), ".debug") > 0 Then Kill rows(0)
        End If
        ' (one that a program still uses is tried again the next time)
        If Not isOurs Or Not FileExists(rows(0)) Then Kill record
    Next
End Sub

' At the start: what IDEs that were ended by force have left goes, but not the texts that nobody saved (Session.LeftBehind).
Public Sub SweepLeftovers()
    Dim f As String, w() As String, list As Collection, k As Long, enc As Long, base As String, job As String, id As Long
    On Error Resume Next
    SweepMade
    base = StateFolder()
    Set list = New Collection
    f = Dir$(JoinPath(base, "*-*"), vbDirectory)
    Do While f <> ""
        w = Split(f, "-")
        Select Case IIf(w(0) Like "make#*", "make", w(0))
        Case "make", "live", "check", "picture", "edit"          ' ("made": SweepMade)
            id = Val(w(1))
            If id > 0 Then If Not IsProcessThere(id) Then list.Add f
        Case "recover"
            ' (without a list: it ended while it wrote the first one or deleted the last one)
            id = Val(w(1))
            If id > 0 Then If Not IsProcessThere(id) Then If Not FileExists(JoinPath(JoinPath(base, f), "list.txt")) Then list.Add f
        End Select
        f = Dir$()
    Loop
    For k = 1 To list.Count
        f = JoinPath(base, list(k))
        If FolderExists(f) Then
            job = WorkOf(LoadText(JoinPath(f, "log.txt"), enc))
            Err.Clear
            If job <> "" Then
                If Not IsProcessThere(Val(Mid$(job, InStrRev(job, "-") + 1))) Then
                    If FolderExists(JoinPath(job, "stub")) Then RemoveFolder JoinPath(job, "stub")
                    If FolderExists(job) Then RemoveFolder job
                End If
            End If
            RemoveTree f
        Else
            Kill f
        End If
    Next
End Sub

' A folder with the folders in it, which have numbers for names (0, 1, 2 ...: what the compiler keeps of a program that can be changed).
Public Sub RemoveTree(ByVal Path As String)
    Dim n As Long
    Do While FolderExists(JoinPath(Path, CStr(n)))
        RemoveFolder JoinPath(Path, CStr(n))
        n = n + 1
    Loop
    RemoveFolder Path
End Sub

' ---------------------------------------------------------------- the head of a module's file

' How many letters of Text belong to the head that the editor does not show, and how many lines.
Public Function HeadSize(ByVal Text As String, ByRef Lines As Long) As Long
    Dim a As Long, e As Long, s As String, depth As Long, n As Long
    Lines = 0
    a = 1
    n = Len(Text)
    Do While a <= n
        e = InStr(a, Text, vbLf)
        If e = 0 Then e = n
        s = LCase$(Trim$(Replace(Replace(Replace(Mid$(Text, a, e - a + 1), vbCr, ""), vbLf, ""), vbTab, " ")))
        If depth > 0 Then
            If s = "end" Or s = "endproperty" Then depth = depth - 1
            If Left$(s, 6) = "begin " Or Left$(s, 13) = "beginproperty" Then depth = depth + 1
        ElseIf s = "begin" Or Left$(s, 6) = "begin " Then
            depth = 1
        ElseIf Left$(s, 8) = "version " Or Left$(s, 13) = "attribute vb_" Or (Lines > 0 And (Left$(s, 7) = "object " Or Left$(s, 7) = "object=")) Then
        Else
            Exit Do
        End If
        Lines = Lines + 1
        a = e + 1
    Loop
    HeadSize = a - 1
End Function

' The value of the line Attribute Name = value in a head.
Public Function AttributeOf(ByVal Head As String, ByVal Name As String) As String
    Dim p As Long, e As Long
    p = InStr(1, Head, "Attribute " & Name & " = ", vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len(Name) + 13
    e = InStr(p, Head, vbLf)
    If e = 0 Then e = Len(Head) + 1
    AttributeOf = Trim$(Replace(Mid$(Head, p, e - p), vbCr, ""))
    If AttributeOf = """" Then AttributeOf = ""
    If Left$(AttributeOf, 1) = """" Then AttributeOf = Replace(Mid$(AttributeOf, 2, Len(AttributeOf) - 2), """""", """")
End Function

' The file of a new module of the kind Kind (a key of a project file) named Name.
Public Function NewModuleText(ByVal Kind As String, ByVal Name As String) As String
    Select Case LCase$(Kind)
    Case "module"
        NewModuleText = "Attribute VB_Name = """ & Name & """" & vbCrLf & "Option Explicit" & vbCrLf & vbCrLf
    Case "class"
        NewModuleText = "VERSION 1.0 CLASS" & vbCrLf & "BEGIN" & vbCrLf & "  MultiUse = -1  'True" & vbCrLf & "  Persistable = 0  'NotPersistable" & vbCrLf & _
            "  DataBindingBehavior = 0  'vbNone" & vbCrLf & "  DataSourceBehavior  = 0  'vbNone" & vbCrLf & "  MTSTransactionMode  = 0  'NotAnMTSObject" & vbCrLf & "END" & vbCrLf & _
            HeadTail(Name, True, False) & "Option Explicit" & vbCrLf & vbCrLf
    Case "mdiform"
        NewModuleText = "VERSION 5.00" & vbCrLf & "Begin VB.MDIForm " & Name & " " & vbCrLf & "   BackColor       =   &H8000000C&" & vbCrLf & "   Caption         =   """ & Name & """" & vbCrLf & _
            "   ClientHeight    =   3195" & vbCrLf & "   ClientLeft      =   60" & vbCrLf & "   ClientTop       =   345" & vbCrLf & "   ClientWidth     =   4680" & vbCrLf & _
            "   LinkTopic       =   """ & Name & """" & vbCrLf & "   StartUpPosition =   3  'Windows Default" & vbCrLf & "End" & vbCrLf & HeadTail(Name, False, True) & "Option Explicit" & vbCrLf & vbCrLf
    Case Else
        Dim cls As String
        Select Case LCase$(Kind)
        Case "form": cls = "Form"
        Case "usercontrol": cls = "UserControl"
        Case "propertypage": cls = "PropertyPage"
        Case Else: cls = "UserDocument"
        End Select
        NewModuleText = "VERSION 5.00" & vbCrLf & "Begin VB." & cls & " " & Name & " " & vbCrLf
        If cls = "Form" Then NewModuleText = NewModuleText & "   Caption         =   """ & Name & """" & vbCrLf
        If cls <> "Form" Then
            ' (what stands in something else has no frame)
            If cls = "PropertyPage" Then NewModuleText = NewModuleText & "   Caption         =   """ & Name & """" & vbCrLf
            NewModuleText = NewModuleText & "   ClientHeight    =   3600" & vbCrLf & "   ClientLeft      =   0" & vbCrLf & "   ClientTop       =   0" & vbCrLf & "   ClientWidth     =   4800" & vbCrLf
            If cls = "UserDocument" Then NewModuleText = NewModuleText & "   HScrollSmallChange=   225" & vbCrLf
            If cls = "PropertyPage" Then NewModuleText = NewModuleText & "   PaletteMode     =   0  'Halftone" & vbCrLf
            NewModuleText = NewModuleText & "   ScaleHeight     =   3600" & vbCrLf & "   ScaleWidth      =   4800" & vbCrLf
            If cls = "UserDocument" Then NewModuleText = NewModuleText & "   VScrollSmallChange=   225" & vbCrLf
            NewModuleText = NewModuleText & "End" & vbCrLf & HeadTail(Name, True, False) & "Option Explicit" & vbCrLf & vbCrLf
            If cls = "UserDocument" Then NewModuleText = Replace(NewModuleText, "VB_Exposed = False", "VB_Exposed = True")
            Exit Function
        End If
        NewModuleText = NewModuleText & "   ClientHeight    =   3195" & vbCrLf & "   ClientLeft      =   60" & vbCrLf & "   ClientTop       =   345" & vbCrLf & "   ClientWidth     =   4680" & vbCrLf
        NewModuleText = NewModuleText & "   LinkTopic       =   """ & Name & """" & vbCrLf
        NewModuleText = NewModuleText & "   ScaleHeight     =   3195" & vbCrLf & "   ScaleWidth      =   4680" & vbCrLf
        NewModuleText = NewModuleText & "   StartUpPosition =   3  'Windows Default" & vbCrLf
        NewModuleText = NewModuleText & "End" & vbCrLf & HeadTail(Name, False, True) & "Option Explicit" & vbCrLf & vbCrLf
    End Select
End Function

Private Function HeadTail(ByVal Name As String, ByVal Creatable As Boolean, ByVal Predeclared As Boolean) As String
    HeadTail = "Attribute VB_Name = """ & Name & """" & vbCrLf & "Attribute VB_GlobalNameSpace = False" & vbCrLf & "Attribute VB_Creatable = " & IIf(Creatable, "True", "False") & vbCrLf & _
        "Attribute VB_PredeclaredId = " & IIf(Predeclared, "True", "False") & vbCrLf & "Attribute VB_Exposed = False" & vbCrLf
End Function

' The name that a module's file gives it.
Public Function NameInFile(ByVal Path As String) As String
    Dim enc As Long, text As String, n As Long
    text = LoadText(Path, enc)
    NameInFile = AttributeOf(Left$(text, HeadSize(text, n)), "VB_Name")
    If NameInFile = "" Then NameInFile = BaseName(Path)
End Function

' Where std-lib is, as the compiler looks for it: beside the program or one folder up. "": it is not there.
Public Function LibraryFolder() As String
    Static found As String
    If found = "" Then
        found = JoinPath(ExeFolder(), "std-lib")
        If Not FolderExists(found) Then found = JoinPath(FolderPart(ExeFolder()), "std-lib")
        If Not FolderExists(found) Then found = ""
    End If
    LibraryFolder = found
End Function
