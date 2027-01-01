VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ProjectDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A project in the IDE: its file line by line, so that what the IDE does not know stays as it was, and its modules.
Option Explicit

Public Path As String               ' "" until it is saved for the first time
Public Folder As String             ' where the paths in it start
Public Dirty As Boolean

Private mLines As TextBuffer
Private mDocs As Collection         ' ModuleDoc
Private mCounts() As Boolean        ' LastKey: the lines that count,
Private mTop As Long                ' where the sections begin (or the end),
Private mOwn As Long                ' and where a new line of the section [UBE] goes; -1: there is no such section
Private mDisk As DiskFile           ' what the IDE has read or written last
Private mKept As String             ' KeepWhole: the text here; "": no

' UBE's own keys, that VB6 does not know; and VB6's in the order in which it writes them, as far as the IDE changes them.
Private Const OWN_KEYS As String = "|console|bare|address|library|librarycopy|visualstyles|manifest|executionlevel|uiaccess|dpiawareness|gdiscaling|longpathaware|activecodepage|heaptype|" & _
    "highresolutionscrolling|printerdriverisolation|disablewindowfiltering|"
Private Const VB_ORDER As String = "|type|reference|object|form|module|class|usercontrol|propertypage|userdocument|resfile32|iconform|startup|helpfile|title|exename32|path32|command32|name|helpcontextid|" & _
    "description|compatiblemode|majorver|minorver|revisionver|autoincrementver|serversupportfiles|versioncomments|versioncompanyname|versionfiledescription|versionlegalcopyright|" & _
    "versionlegaltrademarks|versionproductname|condcomp|compilationtype|optimizationtype|startmode|unattended|retained|threadperobject|maxnumberofthreads|"

Private Sub Class_Initialize()
    Set mLines = New TextBuffer
    Set mDocs = New Collection
    Set mDisk = New DiskFile
End Sub

Public Property Get Docs() As Collection
    Set Docs = mDocs
End Property

' The project's file for the compiler: one that is not saved yet has a name all the same.
Public Property Get PlaceForCompiler() As String
    If Path <> "" Then PlaceForCompiler = Path Else PlaceForCompiler = JoinPath(Folder, Name & ".ube")
End Property

' "" or what is wrong. Modules whose file is missing are listed in Missing.
Public Function Load(ByVal File As String, ByRef Missing As String) As String
    Dim enc As Long, text As String, b() As Byte, n As Long
    On Error GoTo Failed
    n = mDisk.Load(File, b)
    text = DecodeText(b, n, enc)
    mLines.Take text
    mLines.Encoding = enc
    Path = File
    Folder = FolderPart(File)
    ReadModules Missing
    Exit Function
Failed:
    Load = File & ": " & Err.Description
End Function

' As Load, with the text that an IDE that is gone had, and what it knew of the file.
Public Sub Recover(ByVal File As String, ByVal InFolder As String, ByVal Text As String, ByVal DiskState As String, ByRef Missing As String)
    mLines.Take Text
    Path = File
    Folder = InFolder
    mDisk.Print1 = DiskState
    ReadModules Missing
    Dirty = True
End Sub

Public Property Get DiskState() As String
    DiskState = mDisk.Print1
End Property

' Somebody else has changed the file since the IDE has read or written it.
Public Function IsOutside(ByVal Fully As Boolean) As Boolean
    If Path <> "" Then IsOutside = mDisk.IsOther(Path, Fully)
End Function

' Takes the project as its file has it now. The modules that it still has stay open; one that it does not have any more stays in the project when it is not
' saved. "" or why not.
Public Function ReadAgain(ByRef Missing As String) As String
    Dim old As Collection, was As ModuleDoc, d As ModuleDoc, k As Long, j As Long, found As Collection
    Set old = mDocs
    ReadAgain = Load(Path, Missing)
    If ReadAgain <> "" Then Set mDocs = old: Exit Function
    Dirty = False
    Set found = New Collection
    For Each d In mDocs
        For k = 1 To old.Count
            Set was = old(k)
            If was.Kind = d.Kind And was.CopyOf = d.CopyOf And FileKey(was.Path) = FileKey(d.Path) Then
                was.Written = d.Written: was.Path = d.Path
                If Not d.HasForm Then was.Name = d.Name
                Set d = was
                old.Remove k
                Exit For
            End If
        Next
        found.Add d
    Next
    Set mDocs = found
    For Each was In old
        If was.Dirty Then AddDoc was
    Next
End Function

' The file on the disk is empty or has lost its Type=, or it ends within a line of what is here, also half a second later: somebody is just writing it, or was
' interrupted.
Public Function IsBroken() As Boolean
    Dim enc As Long, k As Long, t As String, mine As String
    On Error GoTo Busy
    mine = FileText()
    For k = 1 To 6
        If k > 1 Then mDisk.Rest
        t = LoadText(Path, enc)
        If InStr(1, vbLf & mine, vbLf & "Type=", vbTextCompare) = 0 Or InStr(1, vbLf & t, vbLf & "Type=", vbTextCompare) > 0 Then
            If t = "" Or Len(t) >= Len(mine) Then Exit Function
            If Left$(mine, Len(t)) <> t Or Right$(t, 1) = vbLf Or Mid$(mine, Len(t) + 1, 1) = vbCr Or Mid$(mine, Len(t) + 1, 1) = vbLf Then Exit Function
        End If
    Next
    IsBroken = True
Busy:
End Function

' What is here stays, for the file is broken. Nothing was unsaved: a whole file that comes later is read without a question.
Public Sub KeepWhole()
    Dim isOnly As Boolean
    isOnly = Not Dirty Or IsOnlyKept
    KeepMine
    If isOnly Then mKept = FileText()
End Sub

' It counts as not saved only because of KeepWhole.
Public Property Get IsOnlyKept() As Boolean
    If Dirty And mKept <> "" Then IsOnlyKept = (mKept = FileText())
End Property

' The user keeps the project that is here, or its file is gone.
Public Sub KeepMine()
    mDisk.See Path
    Dirty = True
    mKept = ""
End Sub

' A new project: Kind is the Type= of the project file.
Public Sub Make(ByVal Kind As String, ByVal Name As String, ByVal InFolder As String, ByVal Console As Boolean)
    mLines.Take "Type=" & Kind & vbCrLf & "Startup=""" & IIf(Kind = "Exe", "Sub Main", "(None)") & """" & vbCrLf & "ExeName32=""" & Name & IIf(Kind = "OleDll", ".dll", IIf(Kind = "Control", ".ocx", ".exe")) & """" & vbCrLf & _
        "Name=""" & Name & """" & vbCrLf & IIf(Console, "Console=Yes" & vbCrLf, "") & "MajorVer=1" & vbCrLf & "MinorVer=0" & vbCrLf & "RevisionVer=0" & vbCrLf
    Folder = InFolder
    Dirty = True
End Sub

' Which lines count: those above the first section, and those of the section [UBE] (a .vbp has UBE's own keys there, for VB6 refuses them above).
' The last line that counts is returned.
Private Function LastKey() As Long
    Dim k As Long, s As String, isOn As Boolean
    ReDim mCounts(0 To mLines.Count)
    isOn = True
    mTop = -1: mOwn = -1
    LastKey = -1
    For k = 0 To mLines.Count - 1
        s = Trim$(mLines.Item(k))
        If Left$(s, 1) = "[" Then
            If mTop < 0 Then mTop = k
            isOn = (LCase$(s) = "[ube]")
            If isOn Then mOwn = k + 1
        ElseIf isOn Then
            mCounts(k) = True
            LastKey = k
            If mTop >= 0 And s <> "" Then mOwn = k + 1
        End If
    Next
    If mTop < 0 Then
        mTop = mLines.Count
        If mLines.Item(mTop - 1) = "" Then mTop = mTop - 1
    End If
End Function

' The first line above the sections that has no keys any more: new lines go in front of it.
Private Function EndOfKeys() As Long
    LastKey
    EndOfKeys = mTop
    Do While EndOfKeys > 0
        If Trim$(mLines.Item(EndOfKeys - 1)) <> "" Then Exit Do
        EndOfKeys = EndOfKeys - 1
    Loop
End Function

Private Function KeyAt(ByVal K As Long, ByRef Value As String) As String
    Dim p As Long, s As String
    Value = ""
    If Not mCounts(K) Then Exit Function
    s = mLines.Item(K)
    p = InStr(s, "=")
    If p < 2 Then Exit Function
    KeyAt = LCase$(Trim$(Left$(s, p - 1)))
    Value = Trim$(Mid$(s, p + 1))
End Function

Private Sub ReadModules(ByRef Missing As String)
    Dim k As Long, key As String, value As String, p As Long, d As ModuleDoc
    Set mDocs = New Collection
    For k = 0 To LastKey()
        key = KeyAt(k, value)
        Select Case key
        Case "module", "class", "form", "usercontrol", "propertypage", "userdocument"
            Set d = New ModuleDoc
            d.Kind = key
            p = InStr(value, ";")
            If p > 0 Then d.Name = Trim$(Left$(value, p - 1)): value = Trim$(Mid$(value, p + 1))
            d.Written = value
            d.Path = FullPath(Folder, value)
            Set d.Project = Me
            If FileExists(d.Path) Then
                If d.Name = "" Then d.Name = NameInFile(d.Path)
            Else
                Missing = Missing & d.Path & vbCrLf
                If d.Name = "" Then d.Name = FilePart(d.Path)
            End If
            mDocs.Add d
        Case "librarycopy"
            p = InStr(value, ";")
            If p > 1 Then
                Set d = New ModuleDoc
                d.CopyOf = Replace(Trim$(Left$(value, p - 1)), "\", "/")
                d.Kind = IIf(Extension(d.CopyOf) = "cls", "class", "module")
                d.Written = Trim$(Mid$(value, p + 1))
                d.Path = FullPath(Folder, d.Written)
                Set d.Project = Me
                If FileExists(d.Path) Then d.Name = NameInFile(d.Path) Else Missing = Missing & d.Path & vbCrLf: d.Name = BaseName(FilePart(d.Path))
                mDocs.Add d
            End If
        End Select
    Next
End Sub

' Bare=Yes: a program without an operating system.
Public Property Get IsBare() As Boolean
    IsBare = (LCase$(Setting("Bare")) = "yes")
End Property

' The value of a line, without its quotes; the default when there is none.
Public Function Setting(ByVal Key As String, Optional ByVal Default As String) As String
    Dim k As Long, value As String, found As Boolean
    For k = 0 To LastKey()
        If KeyAt(k, value) = LCase$(Key) Then Setting = value: found = True
    Next
    If Not found Then Setting = Default
    If Len(Setting) >= 2 And Left$(Setting, 1) = """" And Right$(Setting, 1) = """" Then Setting = Replace(Mid$(Setting, 2, Len(Setting) - 2), """""", """")
End Function

' A line that is on or off (compiler/ProjectFile.cls TakeYes); Default when there is none.
Public Function SettingOn(ByVal Key As String, ByVal Default As Boolean) As Boolean
    Select Case LCase$(Setting(Key, IIf(Default, "1", "0")))
    Case "1", "-1", "yes", "true": SettingOn = True
    End Select
End Function

' The values of all lines of Key, a line for each.
Public Function Values(ByVal Key As String) As String
    Dim k As Long, value As String
    For k = 0 To LastKey()
        If KeyAt(k, value) = LCase$(Key) Then Values = Values & value & vbLf
    Next
End Function

' Changes the line of Key, or adds one where VB6 has it; a key of UBE's own goes into the section [UBE] of a .vbp. A line stays as it is when its value
' does not change. RemoveSetting takes it out.
Public Sub PutSetting(ByVal Key As String, ByVal Value As String, ByVal Quoted As Boolean)
    Dim k As Long, was As String, line As String
    If Setting(Key) = Value Then Exit Sub
    line = Key & "=" & IIf(Quoted, """" & Replace(Value, """", """""") & """", Value)
    For k = LastKey() To 0 Step -1
        If KeyAt(k, was) = LCase$(Key) Then
            mLines.Change k, 0, k, Len(mLines.Item(k)), line
            Dirty = True
            Exit Sub
        End If
    Next
    AddLine Key, line
End Sub

Private Sub AddLine(ByVal Key As String, ByVal Text As String)
    Dim k As Long, at As Long, value As String, p As Long
    If LCase$(Extension(Path)) = "vbp" And InStr(OWN_KEYS, "|" & LCase$(Key) & "|") > 0 Then
        LastKey
        If mOwn < 0 Then
            k = mLines.Count
            If mLines.Item(k - 1) = "" Then k = k - 1
            InsertLine k, "[UBE]"
            LastKey
        End If
        InsertLine mOwn, Text
        Exit Sub
    End If
    at = EndOfKeys()
    p = InStr(VB_ORDER, "|" & LCase$(Key) & "|")
    If p > 0 Then
        For k = at - 1 To 0 Step -1
            If KeyAt(k, value) <> "" Then If InStr(Left$(VB_ORDER, p), "|" & KeyAt(k, value) & "|") > 0 Then at = k + 1: Exit For
        Next
    End If
    InsertLine at, Text
End Sub

Public Sub RemoveSetting(ByVal Key As String)
    Dim k As Long, value As String
    For k = LastKey() To 0 Step -1
        If KeyAt(k, value) = LCase$(Key) Then DropLine k
    Next
End Sub

Private Sub DropLine(ByVal K As Long)
    If K < mLines.Count - 1 Then
        mLines.Change K, 0, K + 1, 0, ""
    ElseIf K > 0 Then
        mLines.Change K - 1, Len(mLines.Item(K - 1)), K, Len(mLines.Item(K)), ""
    End If
    Dirty = True
End Sub

' Saved as a .vbp: UBE's own keys go into the section [UBE].
Private Sub OwnKeysDown()
    Dim k As Long, value As String, list As Collection, v As Variant
    Set list = New Collection
    LastKey
    For k = mTop - 1 To 0 Step -1
        If InStr(OWN_KEYS, "|" & KeyAt(k, value) & "|") > 0 And KeyAt(k, value) <> "" Then
            If list.Count = 0 Then list.Add mLines.Item(k) Else list.Add mLines.Item(k), , 1
            DropLine k
            LastKey
        End If
    Next
    For Each v In list
        AddLine Left$(v, InStr(v, "=") - 1), CStr(v)
    Next
End Sub

Private Sub InsertLine(ByVal At As Long, ByVal Text As String)
    If At >= mLines.Count Then
        mLines.Change mLines.Count - 1, Len(mLines.Item(mLines.Count - 1)), mLines.Count - 1, Len(mLines.Item(mLines.Count - 1)), vbCrLf & Text
    Else
        mLines.Change At, 0, At, 0, Text & vbCrLf
    End If
    Dirty = True
End Sub

Public Property Get Name() As String
    Name = Setting("Name")
    If Name = "" Then If Path = "" Then Name = "Project1" Else Name = BaseName(Path)
End Property

' The key of the module's line.
Private Function KeyOf(ByVal Doc As ModuleDoc) As String
    If Doc.CopyOf <> "" Then KeyOf = "librarycopy" Else KeyOf = Doc.Kind
End Function

Private Function LineOf(ByVal Doc As ModuleDoc) As String
    If Doc.CopyOf <> "" Then LineOf = "LibraryCopy=" & Doc.CopyOf & "; " & Doc.Written: Exit Function
    LineOf = Doc.KindShown & "="
    If Doc.Kind = "module" Or Doc.Kind = "class" Then LineOf = LineOf & Doc.Name & "; "
    LineOf = LineOf & Doc.Written
End Function

Private Function FindLine(ByVal Doc As ModuleDoc) As Long
    Dim k As Long, value As String, p As Long
    For k = 0 To LastKey()
        If KeyAt(k, value) = KeyOf(Doc) Then
            p = InStr(value, ";")
            If p > 0 And (Doc.Kind = "module" Or Doc.Kind = "class") Then value = Trim$(Mid$(value, p + 1))
            If value = Doc.Written Then FindLine = k: Exit Function
        End If
    Next
    FindLine = -1
End Function

Public Sub AddDoc(ByVal Doc As ModuleDoc)
    Dim k As Long, at As Long, value As String, key As String
    Set Doc.Project = Me
    Doc.Written = WrittenPath(Folder, Doc.Path)
    If Doc.CopyOf <> "" Then AddLine "LibraryCopy", LineOf(Doc): mDocs.Add Doc: Exit Sub
    at = -1
    For k = 0 To EndOfKeys() - 1
        key = KeyAt(k, value)
        If key = Doc.Kind Then at = k + 1
        If at < 0 And (key = "type" Or key = "reference" Or key = "object") Then at = -k - 2
    Next
    If at < 0 Then at = -at - 1
    InsertLine at, LineOf(Doc)
    mDocs.Add Doc
End Sub

Public Sub RemoveDoc(ByVal Doc As ModuleDoc)
    Dim k As Long
    k = FindLine(Doc)
    If k >= 0 Then DropLine k
    For k = 1 To mDocs.Count
        If mDocs(k) Is Doc Then mDocs.Remove k: Exit For
    Next
End Sub

' The module got another name or file.
Public Sub DocMoved(ByVal Doc As ModuleDoc, ByVal NewName As String, ByVal NewPath As String, Optional ByVal IsMoved As Boolean)
    Dim k As Long, v As Variant
    k = FindLine(Doc)
    ' (the project names a form where it starts and where its icon comes from)
    If NewName <> Doc.Name And Doc.Kind = "form" Then
        For Each v In Array("Startup", "IconForm")
            If LCase$(Setting(v)) = LCase$(Doc.Name) Then PutSetting v, NewName, True
        Next
    End If
    Doc.Name = NewName
    If NewPath <> Doc.Path Or IsMoved Then Doc.Path = NewPath: Doc.Written = WrittenPath(Folder, NewPath)
    If k >= 0 Then If mLines.Item(k) <> LineOf(Doc) And (Doc.Kind = "module" Or Doc.Kind = "class" Or InStr(mLines.Item(k), Doc.Written) = 0) Then mLines.Change k, 0, k, Len(mLines.Item(k)), LineOf(Doc): Dirty = True
End Sub

' (of SaveAs: the paths of the modules start there)
Public Sub Move(ByVal NewPath As String)
    Dim d As ModuleDoc, k As Long, at As Collection, n As Long
    If FileKey(FolderPart(NewPath)) <> FileKey(Folder) Then
        Set at = New Collection
        For Each d In mDocs
            at.Add FindLine(d)
        Next
        Folder = FolderPart(NewPath)
        For Each d In mDocs
            n = n + 1
            d.Written = WrittenPath(Folder, d.Path)
            k = at(n)
            If k >= 0 Then mLines.Change k, 0, k, Len(mLines.Item(k)), LineOf(d)
        Next
    End If
    Path = NewPath
    If LCase$(Extension(Path)) = "vbp" Then OwnKeysDown
    Dirty = True
End Sub

Public Function FileText() As String
    FileText = mLines.Whole()
End Function

' "" or why it could not be; then everything is as it was. A file that somebody else has changed, and the user has not seen that, is not written over.
Public Function Save() As String
    If IsOutside(True) Then Save = Path & " was changed by another program meanwhile and is not written over.": Exit Function
    If mDisk.IsUnread Then Save = Path & UNREAD_FILE: Exit Function
    Save = Write1()
End Function

Private Function Write1() As String
    Dim enc As Long, b() As Byte, n As Long
    On Error GoTo Failed
    enc = mLines.Encoding
    n = EncodeText(FileText(), enc, b)
    Write1 = SaveBytes(Path, b, n)
    If Write1 = "" Then mLines.Encoding = enc: Dirty = False: mDisk.Has b, n
    Exit Function
Failed:
    Write1 = Path & " could not be saved: " & Err.Description
End Function

Public Function SaveAs(ByVal NewPath As String) As String
    Dim text As String, oldPath As String, oldFolder As String, wasDirty As Boolean, written() As String, k As Long, enc As Long
    text = mLines.Whole(): enc = mLines.Encoding
    oldPath = Path: oldFolder = Folder: wasDirty = Dirty
    ReDim written(0 To mDocs.Count)
    For k = 1 To mDocs.Count: written(k) = mDocs(k).Written: Next
    Move NewPath
    SaveAs = Write1()
    If SaveAs = "" Then Exit Function
    mLines.Take text: mLines.Encoding = enc
    Path = oldPath: Folder = oldFolder: Dirty = wasDirty
    For k = 1 To mDocs.Count: mDocs(k).Written = written(k): Next
End Function
