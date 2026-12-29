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

Private Sub Class_Initialize()
    Set mLines = New TextBuffer
    Set mDocs = New Collection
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
    Dim enc As Long, text As String
    On Error GoTo Failed
    text = LoadText(File, enc)
    mLines.Take text
    mLines.Encoding = enc
    Path = File
    Folder = FolderPart(File)
    ReadModules Missing
    Exit Function
Failed:
    Load = File & ": " & Err.Description
End Function

' As Load, with the text that an IDE that is gone had (Text; "": what the file has).
Public Function Recover(ByVal File As String, ByVal InFolder As String, ByVal Text As String, ByRef Missing As String) As String
    If Text = "" Then Recover = Load(File, Missing): Exit Function
    mLines.Take Text
    Path = File
    Folder = InFolder
    ReadModules Missing
    Dirty = True
End Function

' A new project: Kind is the Type= of the project file.
Public Sub Make(ByVal Kind As String, ByVal Name As String, ByVal InFolder As String, ByVal Console As Boolean)
    mLines.Take "Type=" & Kind & vbCrLf & "Startup=""" & IIf(Kind = "Exe", "Sub Main", "(None)") & """" & vbCrLf & "ExeName32=""" & Name & IIf(Kind = "OleDll", ".dll", IIf(Kind = "Control", ".ocx", ".exe")) & """" & vbCrLf & _
        "Name=""" & Name & """" & vbCrLf & IIf(Console, "Console=Yes" & vbCrLf, "") & "MajorVer=1" & vbCrLf & "MinorVer=0" & vbCrLf & "RevisionVer=0" & vbCrLf
    Folder = InFolder
    Dirty = True
End Sub

Private Function EndOfKeys() As Long
    Dim k As Long
    For k = 0 To mLines.Count - 1
        If Left$(Trim$(mLines.Item(k)), 1) = "[" Then Exit For
    Next
    If k = mLines.Count Then If mLines.Item(k - 1) = "" Then k = k - 1
    EndOfKeys = k
End Function

Private Function KeyAt(ByVal K As Long, ByRef Value As String) As String
    Dim p As Long, s As String
    s = mLines.Item(K)
    p = InStr(s, "=")
    If p < 2 Then Exit Function
    KeyAt = LCase$(Trim$(Left$(s, p - 1)))
    Value = Trim$(Mid$(s, p + 1))
End Function

Private Sub ReadModules(ByRef Missing As String)
    Dim k As Long, key As String, value As String, p As Long, d As ModuleDoc
    Set mDocs = New Collection
    For k = 0 To EndOfKeys() - 1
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
    For k = 0 To EndOfKeys() - 1
        If KeyAt(k, value) = LCase$(Key) Then Setting = value: found = True
    Next
    If Not found Then Setting = Default
    If Len(Setting) >= 2 And Left$(Setting, 1) = """" And Right$(Setting, 1) = """" Then Setting = Replace(Mid$(Setting, 2, Len(Setting) - 2), """""", """")
End Function

' The values of all lines of Key, a line for each.
Public Function Values(ByVal Key As String) As String
    Dim k As Long, value As String
    For k = 0 To EndOfKeys() - 1
        If KeyAt(k, value) = LCase$(Key) Then Values = Values & value & vbLf
    Next
End Function

' Changes the line of Key, or adds one. A line stays as it is when its value does not change.
Public Sub PutSetting(ByVal Key As String, ByVal Value As String, ByVal Quoted As Boolean)
    Dim k As Long, was As String, line As String
    If Setting(Key) = Value Then Exit Sub
    line = Key & "=" & IIf(Quoted, """" & Replace(Value, """", """""") & """", Value)
    For k = EndOfKeys() - 1 To 0 Step -1
        If KeyAt(k, was) = LCase$(Key) Then
            mLines.Change k, 0, k, Len(mLines.Item(k)), line
            Dirty = True
            Exit Sub
        End If
    Next
    InsertLine EndOfKeys(), line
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

Private Function LineOf(ByVal Doc As ModuleDoc) As String
    LineOf = Doc.KindShown & "="
    If Doc.Kind = "module" Or Doc.Kind = "class" Then LineOf = LineOf & Doc.Name & "; "
    LineOf = LineOf & Doc.Written
End Function

Private Function FindLine(ByVal Doc As ModuleDoc) As Long
    Dim k As Long, value As String, p As Long
    For k = 0 To EndOfKeys() - 1
        If KeyAt(k, value) = Doc.Kind Then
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
    If k >= 0 Then
        If k < mLines.Count - 1 Then mLines.Change k, 0, k + 1, 0, "" Else mLines.Change k - 1, Len(mLines.Item(k - 1)), k, Len(mLines.Item(k)), ""
        Dirty = True
    End If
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

' Saved as another file: the paths of the modules start there.
Public Sub Move(ByVal NewPath As String)
    Dim d As ModuleDoc, k As Long, at As Collection, n As Long
    If LCase$(FolderPart(NewPath)) <> LCase$(Folder) Then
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
    Dirty = True
End Sub

Public Function FileText() As String
    FileText = mLines.Whole()
End Function

Public Function Save() As String
    Dim enc As Long
    enc = mLines.Encoding
    Save = SaveText(Path, FileText(), enc)
    If Save = "" Then mLines.Encoding = enc: Dirty = False
End Function
