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
Private mBin() As Byte               ' the file beside it as it belongs to mDiskHead, and its DiskFile.Print1; the disk may have another one by now
Private mBinSize As Long
Private mBinPrint As String
Private mBinName As String           ' its name when it was read: so the head names it
Private mBinPacked As String         ' mPieces are those of the mBin with this Print1
Private Type FileState               ' all that is of one file besides its code: it is exchanged as a whole when Undo goes over a ReadAgain
    Head As String
    HeadLines As Long
    SavedHead As String
    DiskHead As String
    Bin() As Byte
    BinSize As Long
    BinPrint As String
    BinName As String
    Plan As Designer
    Fault As String
    Encoding As Long
    Name As String
End Type
Private mStates() As FileState
Private mStateCount As Long
Private mKeptVersion As Long         ' the file was broken when the text was this one, and nothing else was unsaved (KeepWhole); -1: no
Private mKeptHead As String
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
    mKeptVersion = -1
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
    If mBinSize = 0 And mBinPrint = "" Then ReadBeside
    ' (also that it had none: one that came meanwhile is looked at as such, TakeLost)
    If mBinSize > 0 Then
        d.Bin.Give mBinName, mBin, mBinSize
    ElseIf mBinPrint = "-" Then
        d.Bin.Give FilePart(BinaryPath), mBin, 0
    End If
    s = d.Bin.Load(Buffer.Head, FolderPart(Path))
    DesignFault = LossOf(d.Bin)
    s = d.Take(Buffer.Head)
    If s <> "" Then OpenDesign = Name & " cannot be drawn: " & s: Exit Function
    Set Design = d
End Function

' (a recovery does not know the file that is beside the form now: what is drawn of it must be known, or it could not be written again when that file is gone)
Private Sub ReadBeside()
    Dim f As New DiskFile, b() As Byte, n As Long
    On Error GoTo None
    If Not FileExists(BinaryPath) Then Exit Sub
    n = f.Load(BinaryPath, b)
    mBin = b: mBinSize = n: mBinPrint = f.Print1: mBinName = FilePart(BinaryPath)
None:
End Sub

' What is lost in Bin, for the user.
Private Function LossOf(ByVal Bin As FormBin) As String
    If Bin.LostSays = "" Then Exit Function
    If Bin.IsGone() Then
        LossOf = "These parts of " & Name & " are lost:"
    ElseIf Bin.Missing <> "" Then
        LossOf = "The file " & Bin.Missing & " is missing. It has these parts of " & Name & ":"
    Else
        LossOf = "The file " & IIf(LCase$(FilePart(Bin.LostIn)) = LCase$(FilePart(BinaryPath)), BinaryPath, Bin.LostIn) & " is not whole. These parts of " & Name & " are missing:"
    End If
    LossOf = LossOf & vbCrLf & Bin.ListOf(Bin.LostSays) & vbCrLf & vbCrLf
    If Bin.IsGone() Then LossOf = LossOf & Name & " is saved without them." Else LossOf = LossOf & "When you save " & Name & ", they are lost for good. If you have the right file, put it back first."
End Function

' Save, or Save As (AsAnother) into the file NewPath, would leave out lost parts that the user has not been told of, or write over a file that came back and did not give
' everything: what to ask first; LossAgreed is the answer OK. (ShowDoc says the first when the form is shown.)
Public Function LossToTell(ByVal AsAnother As Boolean, Optional ByVal NewPath As String) As String
    Dim isIn As Boolean
    If Not HasForm Or Buffer Is Nothing Then Exit Function
    If AsAnother And InStr(Buffer.Head, """:") > 0 Then If OpenDesign() <> "" Then Exit Function
    If Design Is Nothing Or Not (Dirty Or AsAnother) Then Exit Function
    isIn = TakeLost()
    If Design.Bin.HasLost(Buffer.Head) Then LossToTell = DesignFault
    If Untaken(NewPath) <> "" Then LossToTell = LossToTell & IIf(LossToTell = "", "", vbCrLf & vbCrLf) & Untaken(NewPath)
End Function

Public Sub LossAgreed()
    DesignFault = ""
    If Not Design Is Nothing Then Design.Bin.Agreed
End Sub

' See FormBin.Untaken. NewPath: "" or where the form is saved.
Public Function Untaken(Optional ByVal NewPath As String) As String
    If NewPath = "" Then NewPath = Path
    If Not Design Is Nothing Then Untaken = Design.Bin.Untaken(Buffer.Head, Name, Left$(NewPath, Len(NewPath) - Len(Extension(NewPath))) & BinaryEnding)
End Function

' The form lacks something, and the file that had it is there again or is another one.
Public Function LostIsBack(ByVal Fully As Boolean) As Boolean
    If Not Design Is Nothing And Not IsNew Then LostIsBack = Design.Bin.IsBack(Fully)
End Function

' What the last TakeLost took, for the status line.
Public Property Get TakenSays() As String
    If Not Design Is Nothing Then If Design.Bin.Taken <> "" Then TakenSays = Replace(Left$(Design.Bin.Taken, Len(Design.Bin.Taken) - 1), vbLf, ", ")
End Property

' The file of the pieces that PiecesFor writes, as the head of FileText names it.
Public Property Get PiecesName() As String
    PiecesName = FilePart(BinaryPath)
    If Not Design Is Nothing Then If Design.Bin.HasLost(Buffer.Head) Then PiecesName = Design.Bin.KeptName(PiecesName)
End Property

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
        ' (the head is as it was read, but the disk has another file beside it, or none)
        If mBinSize = 0 Or mBinPrint = mDiskBin.Print1 Then Exit Function
        If mBinPacked <> mBinPrint Then mPieces = mBin: mPiecesSize = mBinSize: mBinPacked = mBinPrint: mPiecesNo = mPiecesNo + 1
        Pack = True
        Exit Function
    End If
    If mPackedFor <> Buffer.Head Then
        mPacked = Design.Bin.Compact(Buffer.Head, FilePart(BinaryPath), mPieces, mPiecesSize)
        mPackedFor = Buffer.Head: mBinPacked = ""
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
    Dim d As Designer, none As String
    Set d = New Designer
    d.BinName = FilePart(BinaryPath)
    If d.Take(Buffer.Head) <> "" Then Exit Sub
    none = d.Bin.LoadFrom(Buffer.Head, FolderPart(Path), File)
    DesignFault = LossOf(d.Bin)
    Set Design = d
    mSavedHead = ""
End Sub

Public Property Get PiecesNo() As Long
    If HasForm Then If Pack() Then PiecesNo = mPiecesNo
End Property

' "" or why it cannot be read.
Public Function OpenText() As String
    Dim enc As Long, text As String, b() As Byte, n As Long
    If Not Buffer Is Nothing Then Exit Function
    On Error GoTo Failed
    text = ReadFile(enc, b, n)
    TakeText text, enc
    mBin = b: mBinSize = n: mBinPrint = mDiskBin.Print1: mBinName = FilePart(BinaryPath)
    Exit Function
Failed:
    OpenText = Path & ": " & Err.Description
End Function

' Bin, BinSize: the file beside it.
Private Function ReadFile(ByRef Encoding As Long, ByRef Bin() As Byte, ByRef BinSize As Long) As String
    Dim b() As Byte, n As Long
    n = mDisk.Load(Path, b)
    BinSize = 0
    If HasForm Then If FileExists(BinaryPath) Then BinSize = mDiskBin.Load(BinaryPath, Bin) Else mDiskBin.See BinaryPath
    ReadFile = DecodeText(b, n, Encoding)
End Function

' Somebody else has changed the file or the one beside it since the IDE has read or written them. Fully: see DiskFile.
Public Function IsOutside(ByVal Fully As Boolean) As Boolean
    If Buffer Is Nothing Or IsNew Then Exit Function
    IsOutside = mDisk.IsOther(Path, Fully)
    If Not IsOutside And HasForm Then IsOutside = mDiskBin.IsOther(BinaryPath, Fully)
End Function

' Text, with the file Bin of BinSize bytes beside it, is only a part of what the IDE has of this file: it is empty or ends in the head, or has lost it, or a piece
' that it names is not there with all its bytes. (Somebody is just writing it, or was interrupted.)
Private Function IsPart(ByVal Text As String, ByRef Bin() As Byte, ByVal BinSize As Long) As Boolean
    Dim head As String, n As Long, lines As Long
    If Trim$(Replace(Replace(Text, vbCr, ""), vbLf, "")) = "" Then IsPart = (Trim$(Replace(Buffer.Head & Buffer.Whole(), vbCrLf, "")) <> ""): Exit Function
    n = HeadSize(Text, lines)
    head = Left$(Text, n)
    If AttributeOf(Buffer.Head, "VB_Name") <> "" And AttributeOf(head, "VB_Name") = "" Then IsPart = True
    If Kind <> "module" Then
        If AttributeOf(Buffer.Head, "VB_Exposed") <> "" And AttributeOf(head, "VB_Exposed") = "" Then IsPart = True
    End If
    If n = Len(Text) And Right$(Text, 1) <> vbLf And Right$(Text, 1) <> vbCr Then If Len(Buffer.Whole()) > 2 Then IsPart = True
    If HasForm And Not IsPart Then IsPart = HasLost(head, Bin, BinSize)
End Function

' Head names a piece that the file beside it does not have whole. (One that was not whole before either does not count: the form is as it was.)
Private Function HasLost(ByVal Head As String, ByRef Bin() As Byte, ByVal BinSize As Long) As Boolean
    Dim reader As New FormBin, rows() As String, was As String, k As Long
    rows = Split(reader.Lacking(Head, FilePart(BinaryPath), Bin, BinSize, mDiskHead, mBinName, mBin, mBinSize), vbLf)
    If UBound(rows) < 1 Then Exit Function
    was = vbLf & reader.Lacking(mDiskHead, mBinName, mBin, mBinSize, "", "", mBin, 0)
    For k = 0 To UBound(rows) - 1
        If InStr(1, was, vbLf & rows(k) & vbLf, vbTextCompare) = 0 Then HasLost = True
    Next
End Function

' The file on the disk is not whole (IsPart), also half a second later.
Public Function IsBroken() As Boolean
    Dim enc As Long, b() As Byte, n As Long, k As Long, now1 As New DiskFile, bin As New DiskFile, t() As Byte, text As String
    On Error GoTo Busy
    For k = 1 To 6
        If k > 1 Then mDisk.Rest
        n = now1.Load(Path, t)
        text = DecodeText(t, n, enc)
        n = 0
        If HasForm Then If FileExists(BinaryPath) Then n = bin.Load(BinaryPath, b)
        If Not IsPart(text, b, n) Then Exit Function
    Next
    IsBroken = True
Busy:
End Function

' The text that is here stays, for that of the disk is broken. Nothing else was unsaved: a whole file that comes later is read without a question.
Public Sub KeepWhole()
    If Not Dirty Then mKeptVersion = Buffer.Version: mKeptHead = Buffer.Head
    KeepMine
End Sub

' It counts as not saved only because of KeepWhole.
Public Property Get IsOnlyKept() As Boolean
    If Buffer Is Nothing Then Exit Property
    IsOnlyKept = (Dirty And mKeptVersion = Buffer.Version And mKeptHead = Buffer.Head)
End Property

' Takes what the files have now, text, head and the pieces beside it: one step for Undo, which brings all of it back; the lines that stay keep their breakpoints
' and bookmarks, and the cursor its line. "" or why not.
Public Function ReadAgain() As String
    Dim enc As Long, text As String, n As Long, lines As Long, caret As Long, top As Long, head As String, b() As Byte, size As Long, known As String
    known = DiskState
    On Error GoTo Failed
    text = ReadFile(enc, b, size)
    If IsPart(text, b, size) Then KeepMine: ReadAgain = Path & ": it is not whole.": Exit Function
    n = HeadSize(text, lines)
    head = Left$(text, n)
    caret = Buffer.LineId(CaretL): top = Buffer.LineId(TopLine)
    mStateCount = mStateCount + 1
    ReDim Preserve mStates(0 To mStateCount)
    mStates(mStateCount) = StateNow()
    Set Design = Nothing
    PutHead head
    mSavedHead = head: mDiskHead = head: mPackedFor = ""
    mBin = b: mBinSize = size: mBinPrint = mDiskBin.Print1: mBinName = FilePart(BinaryPath)
    Buffer.Encoding = enc
    Buffer.TakeAgain Mid$(text, n + 1), mStateCount
    If Buffer.LineOf(caret) >= 0 Then CaretL = Buffer.LineOf(caret)
    If Buffer.LineOf(top) >= 0 Then TopLine = Buffer.LineOf(top)
    If HasForm And AttributeOf(head, "VB_Name") <> "" Then Name = AttributeOf(head, "VB_Name")
    Exit Function
Failed:
    ReadAgain = Path & ": " & Err.Description
    ' (what the disk has is still not known: nothing is written over it)
    DiskState = known
End Function

Private Function StateNow() As FileState
    With StateNow
        .Head = Buffer.Head: .HeadLines = Buffer.HeadLines
        .SavedHead = mSavedHead: .DiskHead = mDiskHead
        If mBinSize > 0 Then .Bin = mBin
        .BinSize = mBinSize: .BinPrint = mBinPrint: .BinName = mBinName
        Set .Plan = Design
        .Fault = DesignFault
        .Encoding = Buffer.Encoding
        .Name = Name
    End With
End Function

' Undo or Redo has gone over a ReadAgain: the rest of the file goes with its text.
Private Sub Buffer_WholeAsked(ByVal Number As Long)
    Dim s As FileState
    s = StateNow()
    With mStates(Number)
        Set Design = Nothing
        PutHead .Head
        mSavedHead = .SavedHead: mDiskHead = .DiskHead: mPackedFor = "": mBinPacked = ""
        If .BinSize > 0 Then mBin = .Bin
        mBinSize = .BinSize: mBinPrint = .BinPrint: mBinName = .BinName
        Set Design = .Plan
        DesignFault = .Fault
        Buffer.Encoding = .Encoding
        Name = .Name
    End With
    mStates(Number) = s
    ' (Save As has given the file another name since: the head must name the one beside it anew)
    If mBinSize > 0 And LCase$(mBinName) <> LCase$(FilePart(BinaryPath)) Then
        If OpenDesign() = "" Then Design.BinName = FilePart(BinaryPath): mSavedHead = ""
    End If
End Sub

' The files that lacked something of this form are looked at again, right before anything is written and when one is another one (LostIsBack; before KeepMine): what was
' lost and is surely in them is taken. True: something was. What could not be taken: Untaken.
Public Function TakeLost() As Boolean
    Dim b() As Byte, n As Long, enc As Long, head As String, lines As Long
    If Not HasForm Or IsNew Or Buffer Is Nothing Then Exit Function
    If Design Is Nothing Then Exit Function
    If Not Design.Bin.IsBack(True) Then Exit Function
    If FileExists(Path) Then
        n = -1
        On Error Resume Next
        n = ReadBytesFile(Path, b)
        On Error GoTo 0
        If n >= 0 Then head = DecodeText(b, n, enc): head = Left$(head, HeadSize(head, lines))
    End If
    ' (the file beside it belongs to another form than this one now, or to this one as it is here: both are written by the next save)
    If Design.Bin.Look(Buffer.Head, BinaryPath, head) Then mSavedHead = ""
    mPackedFor = ""
    TakeLost = (Design.Bin.Taken <> "")
    If DesignFault <> "" Then DesignFault = LossOf(Design.Bin)
End Function

' The user keeps what is here although the file beside the form is another one now. What is lost is taken from it; a form that was never drawn is read for that.
Public Function KeepDrawn() As Boolean
    If HasForm And Not IsNew Then
        If OpenDesign() = "" Then
            KeepDrawn = TakeLost()
        ElseIf mBinSize > 0 Then
            ' (it cannot be read: a file that is not whole must not take the place of the one on the disk)
            If HasLost1() Then mBinSize = 0
        End If
    End If
    KeepMine
End Function

Private Function HasLost1() As Boolean
    Dim reader As New FormBin
    HasLost1 = (reader.Lacking(mDiskHead, mBinName, mBin, mBinSize, "", "", mBin, 0) <> "")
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
    mStateCount = 0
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
    Dim enc As Long, n As Long, k As Long, oldPath As String, oldHead As String, whole As String, isPacked As Boolean, isMoved As Boolean, b() As Byte
    If NewPath = "" Then
        If IsNew And FileExists(Path) Then Save = Path & " is there already: choose another name (Save As).": Exit Function
        If IsOutside(True) Then Save = Path & " was changed by another program meanwhile and is not written over.": Exit Function
        If mDisk.IsUnread Then Save = Path & UNREAD_FILE: Exit Function
        If mDiskBin.IsUnread Then Save = BinaryPath & UNREAD_FILE: Exit Function
    End If
    ' (what has come back since is taken first; a file that did not give everything is not written over before the user has agreed: LossToTell)
    isPacked = TakeLost()
    If Dirty Or NewPath <> "" Then Save = Untaken(NewPath)
    If Save <> "" Then Save = IIf(NewPath = "", Path, NewPath) & " is not saved. " & Save: Exit Function
    If Kind <> "module" And AttributeOf(Buffer.Head, "VB_Name") = "" And AttributeOf(mSavedHead, "VB_Name") <> "" Then
        Save = Path & " is not saved: its head (the controls and settings) is missing here.": Exit Function
    End If
    If NewPath <> "" And HasForm And InStr(Buffer.Head, """:") > 0 And Not IsNew Then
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
    ' (what is lost is not named any more: the form and the file beside it always fit)
    If Not Design Is Nothing Then If Dirty Then whole = Design.DropLost()
    isPacked = False
    If HasForm Then isPacked = Pack()
    n = EncodeText(FileText(), enc, b)
    If isPacked Then Save = SavePair(BinaryPath, mPieces, mPiecesSize, Path, b, n) Else Save = SaveBytes(Path, b, n)
    If Save <> "" Then GoTo Back
    mDisk.Has b, n
    If isPacked Then
        mDiskBin.Has mPieces, mPiecesSize
        mBin = mPieces: mBinSize = mPiecesSize: mBinPrint = mDiskBin.Print1: mBinName = FilePart(BinaryPath)
    ElseIf HasForm Then
        mDiskBin.See BinaryPath
        If isMoved Then mBinSize = 0
    End If
    If HasForm Then mDiskHead = mPacked Else mDiskHead = Buffer.Head
    mSavedHead = Buffer.Head: mPackedFor = ""
    If whole <> "" Then DesignFault = ""
    If isPacked And Not Design Is Nothing Then Design.Bin.Written BinaryPath
    Buffer.Encoding = enc: Buffer.Saved: IsNew = False
    Exit Function
Failed:
    Save = IIf(NewPath = "", Path, NewPath) & " could not be saved: " & Err.Description
Back:
    Path = oldPath: mSavedHead = oldHead: mPackedFor = ""
    If whole <> "" Then Design.PutHeadBack whole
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
