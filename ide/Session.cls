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
Private mKeptNo As Long              ' what KeepTexts wrote last

Private Sub Class_Initialize()
    Set Projects = New Collection
End Sub

Public Sub CloseAll()
    Set Projects = New Collection
    Set Startup = Nothing
    GroupPath = "": GroupDirty = False
End Sub

' Opens a project or a group beside those that are open. "" or what is wrong; Missing: files that are not there.
Public Function OpenFile(ByVal Path As String, ByRef Missing As String) As String
    Dim enc As Long, rows() As String, k As Long, s As String, p As Long, d As ProjectDoc, isStart As Boolean
    On Error GoTo Failed
    If Extension(Path) <> "vbg" Then
        Set d = New ProjectDoc
        OpenFile = d.Load(Path, Missing)
        If OpenFile = "" Then AddProject d
        Exit Function
    End If
    rows = Split(Replace(LoadText(Path, enc), vbCrLf, vbLf), vbLf)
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
    If Startup Is Doc Then
        Set Startup = Nothing
        If Projects.Count > 0 Then Set Startup = Projects(1)
    End If
    GroupDirty = True
End Sub

Public Function SaveGroup() As String
    Dim s As String, d As ProjectDoc, enc As Long
    s = "VBGROUP 5.0" & vbCrLf
    For Each d In Projects
        s = s & IIf(d Is Startup, "StartupProject=", "Project=") & WrittenPath(FolderPart(GroupPath), d.Path) & vbCrLf
    Next
    SaveGroup = SaveText(GroupPath, s, enc)
    If SaveGroup = "" Then GroupDirty = False
End Function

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
    Path = LCase$(FullPath("", Path))
    For Each p In Projects
        For Each d In p.Docs
            If LCase$(d.Path) = Path Or LCase$(FullPath("", d.PlaceForCompiler)) = Path Then Set DocAt = d: Exit Function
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

' Writes what is not saved into Folder, with the list for the compiler's option -texts: its path, "" when all is saved.
' Instead: this text counts as that of the project's file.
Public Function TextsFor(ByVal Project As ProjectDoc, ByVal Folder As String, Optional ByVal Instead As String) As String
    Dim d As ModuleDoc, n As Long, rows As String, enc As Long, s As String
    If Project.Dirty Or Project.Path = "" Or Instead <> "" Then
        enc = ENC_UTF8
        s = SaveText(JoinPath(Folder, "0.txt"), IIf(Instead <> "", Instead, Project.FileText()), enc)
        rows = Project.PlaceForCompiler & vbTab & JoinPath(Folder, "0.txt") & vbLf
    End If
    For Each d In Project.Docs
        If d.Dirty Then
            n = n + 1
            enc = ENC_UTF8
            s = SaveText(JoinPath(Folder, n & ".txt"), d.FileText(), enc)
            rows = rows & d.PlaceForCompiler & vbTab & JoinPath(Folder, n & ".txt") & vbLf
            s = d.PiecesFor(Folder, n & ".frx")
            If s <> "" Then rows = rows & PlaceBeside(d) & vbTab & s & vbTab & "bytes" & vbLf
        End If
    Next
    If rows = "" Then Exit Function
    enc = ENC_UTF8
    TextsFor = JoinPath(Folder, "texts.txt")
    s = SaveText(TextsFor, rows, enc)
End Function

' ---------------------------------------------------------------- recovery

Private Function KeepFolder() As String
    KeepFolder = JoinPath(StateFolder(), "recover-" & ProcessId())
End Function

' Keeps what is not saved, for the case that the IDE ends without a goodbye. No: a number that changes with every edit.
Public Sub KeepTexts(ByVal No As Long)
    Dim p As ProjectDoc, d As ModuleDoc, rows As String, n As Long, enc As Long, f As String, s As String
    If No = mKeptNo Then Exit Sub
    On Error GoTo Failed
    f = KeepFolder()
    If Unsaved() = "" Then
        ForgetKept f
        mKeptNo = No
        Exit Sub
    End If
    MakeFolder f
    For Each p In Projects
        n = n + 1
        rows = rows & "project" & vbTab & p.Path & vbTab & p.Folder & vbTab & IIf(p.Dirty, n & ".txt", "") & vbLf
        enc = ENC_UTF8
        If p.Dirty Then s = SaveText(JoinPath(f, n & ".txt"), p.FileText(), enc)
        For Each d In p.Docs
            If d.Dirty Then
                n = n + 1
                enc = ENC_UTF8
                s = SaveText(JoinPath(f, n & ".txt"), d.FileText(), enc)
                s = d.PiecesFor(f, n & ".frx")
                rows = rows & "module" & vbTab & d.Path & vbTab & d.Kind & vbTab & n & ".txt" & vbTab & d.Name & vbTab & IIf(d.IsNew, 1, 0) & vbTab & d.Buffer.Encoding & vbTab & IIf(s = "", "", n & ".frx") & vbLf
            End If
        Next
    Next
    enc = ENC_UTF8
    s = SaveText(JoinPath(f, "list.txt"), rows, enc)
    mKeptNo = No
Failed:
End Sub

Private Sub ForgetKept(ByVal Folder As String)
    If FolderExists(Folder) Then RemoveFolder Folder
End Sub

' A proper end.
Public Sub ForgetTextsKept()
    ForgetKept KeepFolder()
End Sub

' The folder of an IDE that is gone and left texts behind, or "".
Public Function LeftBehind() As String
    Dim f As String, base As String
    base = StateFolder()
    f = Dir$(JoinPath(base, "recover-*"), vbDirectory)
    Do While f <> ""
        If Not IsProcessThere(Val(Mid$(f, 9))) Then
            If FileExists(JoinPath(JoinPath(base, f), "list.txt")) Then LeftBehind = JoinPath(base, f): Exit Function
        End If
        f = Dir$()
    Loop
End Function

' Opens what was left behind in Folder. "" or what is wrong.
Public Function Restore(ByVal Folder As String) As String
    Dim rows() As String, w() As String, k As Long, enc As Long, p As ProjectDoc, d As ModuleDoc, missing As String, s As String, t As String
    On Error GoTo Failed
    rows = Split(LoadText(JoinPath(Folder, "list.txt"), enc), vbLf)
    For k = 0 To UBound(rows)
        w = Split(rows(k) & String$(8, vbTab), vbTab)
        If w(0) = "project" Then
            Set p = New ProjectDoc
            t = ""
            If w(3) <> "" Then t = LoadText(JoinPath(Folder, w(3)), enc)
            s = p.Recover(w(1), w(2), t, missing)
            If s <> "" Then Restore = Restore & s & vbCrLf Else AddProject p
        ElseIf w(0) = "module" And Not p Is Nothing Then
            For Each d In p.Docs
                If LCase$(d.Path) = LCase$(w(1)) Then
                    t = LoadText(JoinPath(Folder, w(3)), enc)
                    If w(5) = "1" Then d.IsNew = True
                    d.Name = w(4)
                    d.TakeText t, Val(w(6))
                    If w(7) <> "" Then d.TakePieces JoinPath(Folder, w(7))
                    d.Buffer.NeverSaved
                    Exit For
                End If
            Next
        End If
    Next
    Exit Function
Failed:
    Restore = Restore & Err.Description
End Function

' The kept texts were restored or are not wanted: the last ones that were thrown away stay in "discarded".
Public Sub PutAside(ByVal Folder As String)
    Dim f As String
    f = JoinPath(StateFolder(), "discarded")
    ForgetKept f
    On Error Resume Next
    Name Folder As f
End Sub
