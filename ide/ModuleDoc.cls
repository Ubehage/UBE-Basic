VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ModuleDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A module in the IDE: its file and, once it was looked at, its text.
Option Explicit

Public Kind As String               ' the key of its line in the project file, in small letters
Public Name As String
Public FromLibrary As Boolean        ' opened from the library that a project uses: std-lib, or the copy that its Library= names
Public ForProject As ProjectDoc      ' and that project
Public CopyOf As String              ' a file with the project's changed procedures of the library (LibraryCopy=): the library's file, as the line names it; "": a module
Public Path As String
Public Written As String            ' the path as the project file has it
Public Project As ProjectDoc
Public IsNew As Boolean             ' it has no file yet
Public WithEvents Buffer As TextBuffer
Public HeadMoved As Long                   ' lines that the head has grown since the check that the messages are from
Public WithEvents Design As Designer        ' of a form, once it was drawn or its file gets another name
Public DesignFault As String         ' why it cannot be drawn
Private mSavedHead As String         ' the head as it was read or saved
Private mDiskHead As String          ' and how the file has it: there the pieces of the .frx have other places
Private mPackedFor As String         ' the head that the next three belong to
Private mPacked As String
Private mPieces() As Byte
Private mPiecesSize As Long
Private mPiecesNo As Long            ' another one for other pieces
' where its editor was
Public CaretL As Long
Public CaretC As Long
Public TopLine As Long

Public Property Get KindShown() As String
    Select Case Kind
    Case "module": KindShown = "Module"
    Case "class": KindShown = "Class"
    Case "form": KindShown = "Form"
    Case "usercontrol": KindShown = "UserControl"
    Case "propertypage": KindShown = "PropertyPage"
    Case Else: KindShown = "UserDocument"
    End Select
End Property

' A file of the standard library that is looked at from another project: it is never changed there (ide/DESIGN.md "The library").
Public Property Get IsLibrary() As Boolean
    Dim root As String
    If FromLibrary Then IsLibrary = True: Exit Property
    root = LCase$(LibraryFolder()) & PathSeparator()
    If root = PathSeparator() Then Exit Property
    If LCase$(Left$(Path, Len(root))) <> root Then Exit Property
    IsLibrary = True
    If Not Project Is Nothing Then IsLibrary = (LCase$(Left$(Project.Path, Len(root))) <> root)
End Property

' The path as the compiler makes it of the line in the project file.
Public Property Get PlaceForCompiler() As String
    Dim w As String
    If Project Is Nothing Then PlaceForCompiler = Path: Exit Property
    w = Written
    If PathSeparator() = "/" Then w = Replace(w, "\", "/")
    If Mid$(w, 2, 1) = ":" Or Left$(w, 1) = "\" Or Left$(w, 1) = "/" Then PlaceForCompiler = w Else PlaceForCompiler = FolderPart(Project.PlaceForCompiler) & PathSeparator() & w
End Property

' A module that is drawn: a form, a UserControl ...
Public Property Get HasForm() As Boolean
    HasForm = (Kind <> "module" And Kind <> "class")
End Property

' The ending of the file beside it with pictures and lists.
Public Property Get BinaryEnding() As String
    Select Case Kind
    Case "form": BinaryEnding = "frx"
    Case "usercontrol": BinaryEnding = "ctx"
    Case "propertypage": BinaryEnding = "pgx"
    Case "userdocument": BinaryEnding = "dox"
    End Select
End Property

Public Property Get BinaryPath() As String
    BinaryPath = Left$(Path, Len(Path) - Len(Extension(Path))) & BinaryEnding
End Property

' Reads the head so that it can be drawn and changed. "" or why not.
Public Function OpenDesign() As String
    Dim d As Designer, s As String
    If Not Design Is Nothing Then Exit Function
    OpenDesign = OpenText()
    If OpenDesign <> "" Then Exit Function
    Set d = New Designer
    d.BinName = FilePart(BinaryPath)
    ' (a .frx that is missing does not matter for the rest)
    DesignFault = d.Bin.Load(Buffer.Head, FolderPart(Path))
    s = d.Take(Buffer.Head)
    If s <> "" Then OpenDesign = Name & " cannot be drawn: " & s: Exit Function
    Set Design = d
End Function

Private Sub Design_Changed()
    PutHead Design.Head
End Sub

Private Sub Design_Fitted()
    PutHead Design.Head
End Sub

Private Sub PutHead(ByVal Head As String)
    Dim n As Long
    n = Len(Head) - Len(Replace(Head, vbLf, ""))
    Buffer.Head = Head
    HeadMoved = HeadMoved + n - Buffer.HeadLines
    Buffer.HeadLines = n
End Sub

' Other Attribute lines or, of a class, settings.
Public Sub PutLines(ByVal Head As String)
    If Not Design Is Nothing Then Design.PutBack Mid$(Head, InStr(1, Head, "Attribute VB_Name", vbTextCompare)) Else PutHead Head
End Sub

' The head for the file and, in mPieces, what goes beside it. False: the pieces beside it are right as they are.
Private Function Pack() As Boolean
    If Buffer.Head = mSavedHead And Not IsNew Or Design Is Nothing Then
        mPacked = IIf(Buffer.Head = mSavedHead, mDiskHead, Buffer.Head)
        mPackedFor = ""
        Exit Function
    End If
    If mPackedFor <> Buffer.Head Then
        mPacked = Design.Bin.Compact(Buffer.Head, FilePart(BinaryPath), mPieces, mPiecesSize)
        mPackedFor = Buffer.Head
        mPiecesNo = mPiecesNo + 1
    End If
    Pack = mPiecesSize > 0
End Function

' Writes the pieces of a head that is not saved into Folder, for the compiler or a recovery: the path, "" when there are none. FileText goes with them.
Public Function PiecesFor(ByVal Folder As String, ByVal Name As String) As String
    If Not HasForm Then Exit Function
    If Not Pack() Then Exit Function
    PiecesFor = JoinPath(Folder, Name)
    WriteBytesFile PiecesFor, mPieces, mPiecesSize
End Function

' After TakeText: the pieces of that text are in the file File (a recovery).
Public Sub TakePieces(ByVal File As String)
    Dim d As Designer
    Set d = New Designer
    d.BinName = FilePart(BinaryPath)
    If d.Take(Buffer.Head) <> "" Then Exit Sub
    d.Bin.LoadFrom Buffer.Head, File
    Set Design = d
    mSavedHead = ""
End Sub

Public Property Get PiecesNo() As Long
    If HasForm Then If Pack() Then PiecesNo = mPiecesNo
End Property

' "" or why it cannot be read.
Public Function OpenText() As String
    Dim enc As Long, text As String
    If Not Buffer Is Nothing Then Exit Function
    On Error GoTo Failed
    text = LoadText(Path, enc)
    TakeText text, enc
    Exit Function
Failed:
    OpenText = Path & ": " & Err.Description
End Function

Public Sub TakeText(ByVal Text As String, ByVal Encoding As Long)
    Dim n As Long, lines As Long, isFirst As Boolean
    n = HeadSize(Text, lines)
    isFirst = (Buffer Is Nothing)
    If Buffer Is Nothing Then Set Buffer = New TextBuffer: Buffer.HidesNotes = True: Buffer.KeepsCopyMarks = (CopyOf <> "" Or IsLibrary)
    Buffer.Head = Left$(Text, n)
    Buffer.HeadLines = lines
    mSavedHead = Buffer.Head: mDiskHead = Buffer.Head
    Set Design = Nothing
    Buffer.Encoding = Encoding
    Buffer.Take Mid$(Text, n + 1)
    ' (a file of one line or none)
    If Buffer.Count = 1 And lines > 0 And InStr(Buffer.Head, vbCrLf) = 0 Then Buffer.LineEnd = vbLf
    ' (read now, but the program that is on was made from it)
    If isFirst And ProgramIsOn Then Buffer.Keep
End Sub

Public Function FileText() As String
    If HasForm Then Pack: FileText = mPacked & Buffer.Whole() Else FileText = Buffer.Head & Buffer.Whole()
End Function

Public Property Get Dirty() As Boolean
    If IsNew Then Dirty = True: Exit Property
    If Not Buffer Is Nothing Then Dirty = Buffer.Dirty Or Buffer.Head <> mSavedHead
End Property

' NewPath: "" or another place for the file; what is beside it goes too.
Public Function Save(Optional ByVal NewPath As String) As String
    Dim enc As Long, n As Long, k As Long, was() As Byte, wasSize As Long, hasOld As Boolean, oldPath As String, isPacked As Boolean
    If NewPath <> "" And HasForm And InStr(Buffer.Head, """:") > 0 And Not IsNew Then
        ' (the pieces must be known before the file has another name)
        Save = OpenDesign()
        If Save <> "" Then Exit Function
    End If
    oldPath = Path
    If NewPath <> "" Then
        If LCase$(NewPath) <> LCase$(Path) Then mSavedHead = "": mPackedFor = ""
        Path = NewPath
        If Not Design Is Nothing Then Design.BinName = FilePart(BinaryPath)
    End If
    n = Buffer.Count - 1: k = Len(Buffer.Item(n))
    If Dirty And k > 0 Then Buffer.Change n, k, n, k, vbCrLf                         ' (as VB6: a file ends with a line end)
    enc = Buffer.Encoding
    If HasForm Then isPacked = Pack()
    If isPacked Then
        hasOld = FileExists(BinaryPath)
        If hasOld Then wasSize = ReadBytesFile(BinaryPath, was)
        Save = SaveBytes(BinaryPath, mPieces, mPiecesSize)
    End If
    If Save = "" Then
        Save = SaveText(Path, FileText(), enc)
        ' (the two belong together)
        If Save <> "" And isPacked And hasOld Then WriteBytesFile BinaryPath, was, wasSize
    End If
    If Save <> "" Then Path = oldPath: Exit Function
    If HasForm Then mDiskHead = mPacked Else mDiskHead = Buffer.Head
    mSavedHead = Buffer.Head: mPackedFor = ""
    Buffer.Encoding = enc: Buffer.Saved: IsNew = False
End Function

' Another name for the module: the line Attribute VB_Name (and, of a form, the line Begin) says it.
Public Sub Rename(ByVal NewName As String)
    Dim h As String, p As Long, e As Long, problem As String
    problem = OpenText()
    If problem <> "" Then Err.Raise 75, , problem
    If HasForm Then
        If OpenDesign() = "" Then Design.RenameRoot NewName: Exit Sub
    End If
    h = Buffer.Head
    p = InStr(1, h, "Attribute VB_Name = """, vbTextCompare)
    If p > 0 Then
        p = p + 21
        e = InStr(p, h, """")
        h = Left$(h, p - 1) & NewName & Mid$(h, e)
    ElseIf Kind = "module" Then
        h = "Attribute VB_Name = """ & NewName & """" & Buffer.LineEnd & h
        Buffer.HeadLines = Buffer.HeadLines + 1
    End If
    If Kind <> "module" And Kind <> "class" Then
        p = InStr(1, h, "Begin VB.", vbTextCompare)
        If p > 0 Then
            p = InStr(p, h, " " & Name, vbTextCompare)
            If p > 0 Then h = Left$(h, p) & NewName & Mid$(h, p + 1 + Len(Name))
        End If
    End If
    Buffer.Head = h
End Sub
