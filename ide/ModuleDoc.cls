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
Private mDisk As DiskFile            ' what the IDE has read or written last: the file, and the one beside it
Private mDiskBin As DiskFile
Private mText As String              ' FileText, for mTextFor and mTextHead
Private mTextFor As Long
Private mTextHead As String
' where its editor was
Public CaretL As Long
Public CaretC As Long
Public TopLine As Long

Private Sub Class_Initialize()
    Set mDisk = New DiskFile: Set mDiskBin = New DiskFile
End Sub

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
    root = FileKey(LibraryFolder()) & PathSeparator()
    If root = PathSeparator() Then Exit Property
    If FileKey(Left$(Path, Len(root))) <> root Then Exit Property
    IsLibrary = True
    If Not Project Is Nothing Then IsLibrary = (FileKey(Left$(Project.Path, Len(root))) <> root)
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
    text = ReadFile(enc)
    TakeText text, enc
    Exit Function
Failed:
    OpenText = Path & ": " & Err.Description
End Function

Private Function ReadFile(ByRef Encoding As Long) As String
    Dim b() As Byte, n As Long
    n = mDisk.Load(Path, b)
    If HasForm Then mDiskBin.See BinaryPath
    ReadFile = DecodeText(b, n, Encoding)
End Function

' Somebody else has changed the file or the one beside it since the IDE has read or written them. Fully: see DiskFile.
Public Function IsOutside(ByVal Fully As Boolean) As Boolean
    If Buffer Is Nothing Or IsNew Then Exit Function
    IsOutside = mDisk.IsOther(Path, Fully)
    If Not IsOutside And HasForm Then IsOutside = mDiskBin.IsOther(BinaryPath, Fully)
End Function

' Takes the text that the file has now: one step for Undo; the lines that stay keep their breakpoints and bookmarks, and the cursor its line. "" or why not.
Public Function ReadAgain() As String
    Dim enc As Long, text As String, n As Long, lines As Long, caret As Long, top As Long, head As String
    On Error GoTo Failed
    text = ReadFile(enc)
    n = HeadSize(text, lines)
    head = Left$(text, n)
    caret = Buffer.LineId(CaretL): top = Buffer.LineId(TopLine)
    If Not Design Is Nothing Then Set Design = Nothing
    Buffer.Head = head
    HeadMoved = HeadMoved + lines - Buffer.HeadLines
    Buffer.HeadLines = lines
    mSavedHead = head: mDiskHead = head: mPackedFor = ""
    Buffer.Encoding = enc
    Buffer.TakeAgain Mid$(text, n + 1)
    If Buffer.LineOf(caret) >= 0 Then CaretL = Buffer.LineOf(caret)
    If Buffer.LineOf(top) >= 0 Then TopLine = Buffer.LineOf(top)
    If HasForm And AttributeOf(head, "VB_Name") <> "" Then Name = AttributeOf(head, "VB_Name")
    Exit Function
Failed:
    ReadAgain = Path & ": " & Err.Description
End Function

' The user keeps the text that is here, or the file is gone: what the disk has now is known, and the text is not saved.
Public Sub KeepMine()
    mDisk.See Path
    If HasForm Then mDiskBin.See BinaryPath
    Buffer.NeverSaved
End Sub

Public Property Get HasFile() As Boolean
    HasFile = FileExists(Path)
End Property

' What the list of a recovery says of the files on the disk.
Public Property Get DiskState() As String
    DiskState = mDisk.Print1 & "/" & mDiskBin.Print1
End Property

Public Property Let DiskState(ByVal Text As String)
    mDisk.Print1 = Split(Text & "/", "/")(0)
    mDiskBin.Print1 = Split(Text & "/", "/")(1)
End Property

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
    ' (read now, but the program that is on was made from it, or the compiler reads it just now)
    If isFirst Then If ProgramIsOn Then Buffer.Keep Else Buffer.Hold
End Sub

Public Function FileText() As String
    Dim head As String
    If HasForm Then Pack: head = mPacked Else head = Buffer.Head
    ' (asked for each check and compilation)
    If mTextFor <> Buffer.Version Or mTextHead <> head Or mText = "" Then mText = head & Buffer.Whole(): mTextFor = Buffer.Version: mTextHead = head
    FileText = mText
End Function

Public Property Get Dirty() As Boolean
    If IsNew Then Dirty = True: Exit Property
    If Not Buffer Is Nothing Then Dirty = Buffer.Dirty Or Buffer.Head <> mSavedHead
End Property

' NewPath: "" or another place for the file; what is beside it goes too. When it cannot be saved, everything is as it was.
' A file that somebody else has changed, and the user has not seen that, is not written over: Session.LookOutside comes first.
Public Function Save(Optional ByVal NewPath As String) As String
    Dim enc As Long, n As Long, k As Long, oldPath As String, oldHead As String, isPacked As Boolean, isMoved As Boolean, b() As Byte
    If NewPath = "" Then
        If IsNew And FileExists(Path) Then Save = Path & " is there already: choose another name (Save As).": Exit Function
        If IsOutside(True) Then Save = Path & " was changed by another program meanwhile and is not written over.": Exit Function
    ElseIf HasForm And InStr(Buffer.Head, """:") > 0 And Not IsNew Then
        ' (the pieces must be known before the file has another name)
        Save = OpenDesign()
        If Save <> "" Then Exit Function
    End If
    On Error GoTo Failed
    oldPath = Path: oldHead = mSavedHead
    If NewPath <> "" Then isMoved = (NewPath <> Path)
    n = Buffer.Count - 1: k = Len(Buffer.Item(n))
    If (Dirty Or isMoved) And k > 0 Then Buffer.Change n, k, n, k, vbCrLf            ' (as VB6: a file ends with a line end)
    If isMoved Then
        mSavedHead = "": mPackedFor = ""
        Path = NewPath
        If Not Design Is Nothing Then Design.BinName = FilePart(BinaryPath)
    End If
    enc = Buffer.Encoding
    If HasForm Then isPacked = Pack()
    n = EncodeText(FileText(), enc, b)
    If isPacked Then Save = SavePair(BinaryPath, mPieces, mPiecesSize, Path, b, n) Else Save = SaveBytes(Path, b, n)
    If Save <> "" Then GoTo Back
    mDisk.Has b, n
    If isPacked Then mDiskBin.Has mPieces, mPiecesSize Else If HasForm Then mDiskBin.See BinaryPath
    If HasForm Then mDiskHead = mPacked Else mDiskHead = Buffer.Head
    mSavedHead = Buffer.Head: mPackedFor = ""
    Buffer.Encoding = enc: Buffer.Saved: IsNew = False
    Exit Function
Failed:
    Save = IIf(NewPath = "", Path, NewPath) & " could not be saved: " & Err.Description
Back:
    Path = oldPath: mSavedHead = oldHead: mPackedFor = ""
    If isMoved And Not Design Is Nothing Then Design.BinName = FilePart(BinaryPath)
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
