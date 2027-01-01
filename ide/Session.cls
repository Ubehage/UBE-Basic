VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Session"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The projects that are open, and the texts that wait for a recovery.
Option Explicit

Public Projects As Collection        ' ProjectDoc
Public Startup As ProjectDoc         ' the one that F5 starts
Public GroupPath As String           ' "" when no group is open
Public GroupDirty As Boolean
Private mDisk As DiskFile            ' the group's file as it was read or written last
Private mKeptNo As Long              ' what KeepTexts wrote last,
Private mKeepIn As String            ' its folder
Private mRound As Long               ' and how often it has written

Private Sub Class_Initialize()
    Set Projects = New Collection
    Set mDisk = New DiskFile
End Sub

Public Sub CloseAll()
    Dim p As ProjectDoc
    For Each p In Projects: LetGo p: Next
    Set Projects = New Collection
    Set Startup = Nothing
    GroupPath = "": GroupDirty = False
End Sub

' Project is closed. It and its modules keep each other in memory for as long as they know each other.
Private Sub LetGo(ByVal Project As ProjectDoc)
    Dim d As ModuleDoc
    For Each d In Project.Docs: Set d.Project = Nothing: Next
End Sub

' Opens a project or a group beside those that are open. "" or what is wrong; Missing: files that are not there.
Public Function OpenFile(ByVal Path As String, ByRef Missing As String) As String
    Dim enc As Long, rows() As String, k As Long, s As String, p As Long, d As ProjectDoc, isStart As Boolean, b() As Byte, n As Long
    On Error GoTo Failed
    If Extension(Path) <> "vbg" Then
        Set d = New ProjectDoc
        OpenFile = d.Load(Path, Missing)
        If OpenFile = "" Then AddProject d
        Exit Function
    End If
    n = mDisk.Load(Path, b)
    rows = Split(Replace(DecodeText(b, n, enc), vbCrLf, vbLf), vbLf)
    For k = 0 To UBound(rows)
        s = Trim$(rows(k))
        p = InStr(s, "=")
        isStart = LCase$(Left$(s, p)) = "startupproject="
        If p > 0 And (isStart Or LCase$(Left$(s, p)) = "project=") Then
            Set d = New ProjectDoc
            s = d.Load(FullPath(FolderPart(Path), Trim$(Mid$(s, p + 1))), Missing)
            If s <> "" Then
                OpenFile = OpenFile & s & vbCrLf
            Else
                AddProject d
                If isStart Then Set Startup = d
            End If
        End If
    Next
    GroupPath = Path: GroupDirty = False
    Exit Function
Failed:
    OpenFile = Path & ": " & Err.Description
End Function

Public Sub AddProject(ByVal Doc As ProjectDoc)
    Projects.Add Doc
    If Startup Is Nothing Then Set Startup = Doc
    GroupDirty = True
End Sub

Public Sub RemoveProject(ByVal Doc As ProjectDoc)
    Dim k As Long
    For k = 1 To Projects.Count
        If Projects(k) Is Doc Then Projects.Remove k: Exit For
    Next
    LetGo Doc
    If Startup Is Doc Then
        Set Startup = Nothing
        If Projects.Count > 0 Then Set Startup = Projects(1)
    End If
    GroupDirty = True
End Sub

' The group's file has been changed by another program since it was read or written here.
Public Property Get GroupIsOutside() As Boolean
    If GroupPath <> "" Then GroupIsOutside = mDisk.IsOther(GroupPath, True)
End Property

Public Function SaveGroup() As String
    Dim s As String, d As ProjectDoc, enc As Long, b() As Byte, n As Long
    s = "VBGROUP 5.0" & vbCrLf
    For Each d In Projects
        s = s & IIf(d Is Startup, "StartupProject=", "Project=") & WrittenPath(FolderPart(GroupPath), d.Path) & vbCrLf
    Next
    n = EncodeText(s, enc, b)
    ' (whether another program has changed it was asked before)
    If Not GroupIsOutside Then If mDisk.IsUnread Then SaveGroup = GroupPath & UNREAD_FILE: Exit Function
    SaveGroup = SaveBytes(GroupPath, b, n)
    If SaveGroup = "" Then GroupDirty = False: mDisk.Has b, n
End Function

' ---------------------------------------------------------------- files that somebody else changes (ide/DESIGN.md)

' Looks at the files of the open texts and projects. One that is not changed here is read again: it, a ModuleDoc or a ProjectDoc, goes into Again. One that is
' changed here too goes into Both: the user is asked, and ReadAgain or KeepMine of it is the answer. One that is gone stays here and is not saved any more:
' Gone. One that is empty or only a part now stays here too: Broken. Fully: see DiskFile; Only: this text alone. Said: what could not be read.
Public Sub LookOutside(ByVal Fully As Boolean, ByVal Only As ModuleDoc, ByVal Again As Collection, ByVal Both As Collection, ByVal Gone As Collection, ByVal Broken As Collection, ByRef Said As String)
    Dim p As ProjectDoc, d As ModuleDoc, s As String
    If Only Is Nothing Then
        For Each p In Projects
            If p.IsOutside(Fully) Then
                If Not FileExists(p.Path) Then
                    p.KeepMine
                    Gone.Add p
                ElseIf p.IsBroken() Then
                    p.KeepWhole
                    Broken.Add p
                ElseIf p.Dirty And Not p.IsOnlyKept Then
                    Both.Add p
                Else
                    s = p.ReadAgain(Said)
                    If s = "" Then Again.Add p Else Said = Said & s & vbCrLf
                End If
            End If
        Next
    End If
    For Each p In Projects
        For Each d In p.Docs
            If Only Is Nothing Or d Is Only Then
                If d.IsOutside(Fully) Then
                    If Not d.HasFile Then
                        d.KeepMine
                        Gone.Add d
                    ElseIf d.IsBroken() Then
                        d.KeepWhole
                        Broken.Add d
                    ElseIf d.Dirty And Not d.IsOnlyKept Then
                        Both.Add d
                    Else
                        s = d.ReadAgain()
                        If s = "" Then Again.Add d Else Said = Said & s & vbCrLf
                    End If
                End If
            End If
        Next
    Next
End Sub

' Everything that is not saved: a list for the user, "" for none.
Public Function Unsaved() As String
    Dim p As ProjectDoc, d As ModuleDoc
    For Each p In Projects
        If p.Dirty Then Unsaved = Unsaved & p.Name & IIf(p.Path = "", "", " (" & FilePart(p.Path) & ")") & vbCrLf
        For Each d In p.Docs
            If d.Dirty Then Unsaved = Unsaved & "    " & d.Name & " (" & FilePart(d.Path) & ")" & vbCrLf
        Next
    Next
End Function

Public Function DocAt(ByVal Path As String) As ModuleDoc
    Dim p As ProjectDoc, d As ModuleDoc
    Path = FileKey(FullPath("", Path))
    For Each p In Projects
        For Each d In p.Docs
            If FileKey(d.Path) = Path Or FileKey(FullPath("", d.PlaceForCompiler)) = Path Then Set DocAt = d: Exit Function
        Next
    Next
End Function

' The module of that name; WithCopies: or else the project's copy file of the library's module of that name.
Public Function DocNamed(ByVal Project As ProjectDoc, ByVal Name As String, Optional ByVal WithCopies As Boolean) As ModuleDoc
    Dim d As ModuleDoc
    If Project Is Nothing Then Exit Function
    For Each d In Project.Docs
        If LCase$(d.Name) = LCase$(Name) Then
            If d.CopyOf = "" Then Set DocNamed = d: Exit Function
            If WithCopies Then Set DocNamed = d
        End If
    Next
End Function

' ---------------------------------------------------------------- the texts for the compiler's own process

' Writes the project's file and every module whose text is open into Folder, as the editor shows them, with the list for the compiler's option -texts: its path.
' Instead: this text counts as that of the project's file. An error when one cannot be written.
Public Function TextsFor(ByVal Project As ProjectDoc, ByVal Folder As String, Optional ByVal Instead As String) As String
    Dim d As ModuleDoc, n As Long, rows As String, s As String
    WriteText JoinPath(Folder, "0.txt"), IIf(Instead <> "", Instead, Project.FileText())
    rows = Project.PlaceForCompiler & vbTab & JoinPath(Folder, "0.txt") & vbLf
    For Each d In Project.Docs
        If Not d.Buffer Is Nothing Then
            n = n + 1
            WriteText JoinPath(Folder, n & ".txt"), d.FileText()
            rows = rows & d.PlaceForCompiler & vbTab & JoinPath(Folder, n & ".txt") & vbLf
            s = d.PiecesFor(Folder, n & ".frx")
            If s <> "" Then rows = rows & PlaceBeside(d) & vbTab & s & vbTab & "bytes" & vbLf
        End If
    Next
    TextsFor = JoinPath(Folder, "texts.txt")
    WriteText TextsFor, rows
End Function

' ---------------------------------------------------------------- recovery

' A list, and the files that it names. Each round writes new files, then the list takes the place of the one before in one step, then the files of that one go:
' ended at any moment, there is a list with all its files. Rows of the list: "group", "project", "module", with Tabs between.

' The folder of this process. (One that is there already is of an IDE that is gone and had the same number.)
Private Function KeepFolder() As String
    Dim k As Long
    If mKeepIn = "" Then
        mKeepIn = JoinPath(StateFolder(), "recover-" & ProcessId())
        For k = 2 To 99
            If Not FolderExists(mKeepIn) Then Exit For
            mKeepIn = JoinPath(StateFolder(), "recover-" & ProcessId() & "-" & k)
        Next
    End If
    KeepFolder = mKeepIn
End Function

' Keeps what is not saved, for the case that the IDE ends without a goodbye. No: a number that changes with every edit. "" or why it could not be:
' then the texts of the last time are still there, and the next call tries again.
Public Function KeepTexts(ByVal No As Long) As String
    Dim p As ProjectDoc, d As ModuleDoc, rows As String, n As Long, f As String, s As String, t As String, enc As Long, before As String
    If No = mKeptNo Then Exit Function
    On Error GoTo Failed
    If Unsaved() = "" Then
        ForgetTextsKept
        mKeptNo = No
        Exit Function
    End If
    f = KeepFolder()
    If Not FolderExists(f) Then MakeFolder f
    mRound = mRound + 1
    before = mRound & "-"
    If GroupPath <> "" Then rows = "group" & vbTab & GroupPath & vbTab & IIf(GroupDirty, 1, 0) & vbTab & mDisk.Print1 & vbLf
    For Each p In Projects
        n = n + 1
        WriteText JoinPath(f, before & n & ".txt"), p.FileText()
        rows = rows & "project" & vbTab & p.Path & vbTab & p.Folder & vbTab & before & n & ".txt" & vbTab & IIf(p.Dirty, 1, 0) & vbTab & IIf(p Is Startup, 1, 0) & vbTab & p.DiskState & vbLf
        For Each d In p.Docs
            If d.Dirty Then
                n = n + 1
                WriteText JoinPath(f, before & n & ".txt"), d.FileText()
                s = d.PiecesFor(f, before & n & ".frx", True)
                FileStep
                rows = rows & "module" & vbTab & d.Path & vbTab & d.Kind & vbTab & before & n & ".txt" & vbTab & d.Name & vbTab & IIf(d.IsNew, 1, 0) & vbTab & d.Buffer.Encoding & vbTab & IIf(s = "", "", before & n & ".frx") & vbTab & _
                    d.DiskState & vbTab & d.CopyOf & vbLf
            End If
        Next
    Next
    ' (the number of this process may be another program's by the time somebody looks for these texts)
    rows = rows & "ide" & vbTab & ProcessBirth(ProcessId()) & vbLf
    enc = ENC_UTF8
    t = SaveText(JoinPath(f, "list.txt"), rows, enc)
    If t <> "" Then
        KeepTexts = t
        DropRound f, before, True
        Exit Function
    End If
    mKeptNo = No
    DropRound f, before, False
    Exit Function
Failed:
    KeepTexts = f & ": " & Err.Description
    If before <> "" Then DropRound f, before, True
End Function

' Deletes the files of the round Before (its names begin with it), or those of all others.
Private Sub DropRound(ByVal Folder As String, ByVal Before As String, ByVal This As Boolean)
    Dim f As String, list As Collection, v As Variant
    On Error Resume Next
    Set list = New Collection
    f = Dir$(JoinPath(Folder, "*"))
    Do While f <> ""
        If f <> "list.txt" And (Left$(f, Len(Before)) = Before) = This Then list.Add f
        f = Dir$()
    Loop
    For Each v In list
        Kill JoinPath(Folder, CStr(v))
        FileStep
    Next
End Sub

' The list goes first: a folder without one is not asked about.
Private Sub ForgetKept(ByVal Folder As String)
    If Not FolderExists(Folder) Then Exit Sub
    If FileExists(JoinPath(Folder, "list.txt")) Then Kill JoinPath(Folder, "list.txt"): FileStep
    RemoveFolder Folder
    FileStep
End Sub

' All is saved, or a proper end.
Public Sub ForgetTextsKept()
    If mKeepIn <> "" Then ForgetKept mKeepIn: mKeepIn = ""
End Sub

' The folder of an IDE that is gone and left texts behind, or "".
Public Function LeftBehind() As String
    Dim f As String, base As String
    base = StateFolder()
    f = Dir$(JoinPath(base, "recover-*"), vbDirectory)
    Do While f <> ""
        If JoinPath(base, f) <> mKeepIn And FileExists(JoinPath(JoinPath(base, f), "list.txt")) Then
            If Val(Mid$(f, 9)) = ProcessId() Or Not IsProcessThere(Val(Mid$(f, 9))) Or IsOfAnother(JoinPath(base, f), Val(Mid$(f, 9))) Then LeftBehind = JoinPath(base, f): Exit Function
        End If
        f = Dir$()
    Loop
End Function

' The process with the number Id is not the IDE that kept the texts in Folder: it began at another time.
Private Function IsOfAnother(ByVal Folder As String, ByVal Id As Long) As Boolean
    Dim t As String, enc As Long, p As Long
    On Error GoTo Busy
    t = LoadText(JoinPath(Folder, "list.txt"), enc)
    p = InStrRev(t, vbLf & "ide" & vbTab)
    If p = 0 Then Exit Function
    t = Replace(Replace(Mid$(t, p + 5), vbLf, ""), vbCr, "")
    IsOfAnother = (t <> "" And t <> ProcessBirth(Id))
Busy:
End Function

' Opens what was left behind in Folder. "" or what is wrong; what can be read is there all the same.
Public Function Restore(ByVal Folder As String) As String
    Dim rows() As String, w() As String, k As Long, enc As Long, p As ProjectDoc, d As ModuleDoc, missing As String, s As String
    On Error GoTo Failed
    rows = Split(LoadText(JoinPath(Folder, "list.txt"), enc), vbLf)
    On Error GoTo 0
    For k = 0 To UBound(rows)
        w = Split(rows(k) & String$(10, vbTab), vbTab)
        s = ""
        Select Case w(0)
        Case "group"
            GroupPath = w(1): mDisk.Print1 = w(3)
        Case "project"
            Set p = New ProjectDoc
            s = RestoreProject(p, Folder, w, missing)
            If s = "" Then
                AddProject p
                If w(5) = "1" Then Set Startup = p
            Else
                Set p = Nothing
            End If
        Case "module"
            If Not p Is Nothing Then s = RestoreDoc(p, Folder, w) Else s = w(1) & ": its project could not be read. The text is in " & JoinPath(Folder, w(3)) & "."
        End Select
        If s <> "" Then Restore = Restore & s & vbCrLf
    Next
    w = Split(rows(0) & String$(4, vbTab), vbTab)
    GroupDirty = (GroupPath = "" Or w(2) <> "0")
    ' (one whose text was kept is not missing)
    missing = ""
    For Each p In Projects
        For Each d In p.Docs
            If d.Buffer Is Nothing And Not d.HasFile Then missing = missing & d.Path & vbCrLf
        Next
    Next
    If missing <> "" Then Restore = Restore & "These files were not found:" & vbCrLf & missing
    Exit Function
Failed:
    Restore = Restore & Err.Description
End Function

Private Function RestoreProject(ByVal P As ProjectDoc, ByVal Folder As String, W() As String, ByRef Missing As String) As String
    Dim enc As Long, t As String
    On Error GoTo Failed
    ' (one that was saved is read from its file, unless that is gone)
    If W(4) = "0" Or W(3) = "" Then If FileExists(W(1)) Or W(3) = "" Then RestoreProject = P.Load(W(1), Missing): Exit Function
    t = LoadText(JoinPath(Folder, W(3)), enc)
    P.Recover W(1), W(2), t, W(6), Missing
    If W(4) = "0" Then P.KeepMine
    Exit Function
Failed:
    RestoreProject = W(1) & ": " & Err.Description
End Function

Private Function RestoreDoc(ByVal P As ProjectDoc, ByVal Folder As String, W() As String) As String
    Dim enc As Long, t As String, d As ModuleDoc, isThere As Boolean
    On Error GoTo Failed
    t = LoadText(JoinPath(Folder, W(3)), enc)
    For Each d In P.Docs
        If FileKey(d.Path) = FileKey(W(1)) Then isThere = True: Exit For
    Next
    If Not isThere Then
        Set d = New ModuleDoc
        d.Kind = W(2): d.Path = W(1): d.CopyOf = W(9)
    End If
    d.Name = W(4)
    If W(5) = "1" Then d.IsNew = True
    d.TakeText t, Val(W(6))
    If W(7) <> "" Then d.TakePieces JoinPath(Folder, W(7))
    d.DiskState = W(8)
    d.Buffer.NeverSaved
    If Not isThere Then P.AddDoc d
    Exit Function
Failed:
    RestoreDoc = W(1) & ": " & Err.Description
End Function

' The kept texts were restored or are not wanted: the last ones that were thrown away stay in "discarded".
Public Sub PutAside(ByVal Folder As String)
    Dim f As String, k As Long
    On Error Resume Next
    f = JoinPath(StateFolder(), "discarded")
    ' (a virus scanner may just have a file of it open: what stays here would be offered again, in place of something newer)
    For k = 1 To 20
        ForgetKept f
        Name Folder As f
        If Not FolderExists(Folder) Then Exit For
        mDisk.Rest
    Next
End Sub
