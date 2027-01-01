VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RunDesk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Compiling, running and break mode: between the main window and the debugger's engine.
Option Explicit

Public Enum DeskState
    dskDesign = 0
    dskCompiling = 1
    dskRunning = 2
    dskBreak = 3
End Enum

Private WithEvents mBug As Debugger
Private mJob As MakeJob
Private mProject As ProjectDoc           ' the one that runs, or is made
Private mParts As Collection             ' RunPart: the components of the group that it uses, each after those that it uses itself; the last is the program
Private mMade As Collection              ' components of the last run, which serve again when they have not changed
Private mNow As RunPart                  ' the one that the compiler works for
Private mSaid As String                  ' what it said of those before
Private mStamp As String                 ' what it makes mNow of (RunPart.StampNow)
Private mFile As String                  ' the program for debugging
Private mGone As Collection              ' files and folders of runs that are over, to be deleted
Private mStarts As Boolean               ' the compiler works for a start, not for Make
Private mOutput As String
Private mInto As Boolean
Private mAgain As Boolean                ' Restart: start when it has ended
Private mToDoc As ModuleDoc              ' Run To Cursor in design mode: where it is to stop
Private mToLine As Long
Private mEnding As Boolean               ' End was chosen: its exit code says nothing
Private mFrame As Long                   ' the procedure of the call stack that Locals shows
Private mOpened As String                ' the variables that are open: vbLf, expression, vbLf ...
Private mBegan As Double
Private mPrograms As Long                ' counts the programs, and the changes that they took
Private mStarted As Double               ' when the program was started
Private mFresh As String                 ' a changed component that the program has not loaded: it is made anew, with this folder
Private mTrying As Boolean               ' before that: whether the programs that use it could go on with it
Private mPatching As Boolean             ' the compiler makes the changes for the program that is stopped; then:
Private mThen As String                  ' the command that waits for it, with its place or its text
Private mThenDoc As ModuleDoc
Private mThenLine As Long
Private mThenText As String
Private mShown As Long                   ' the seconds in the status line

Private Const PATIENCE As Long = 300     ' a line of the Immediate window that takes longer: the program runs, and can be stopped or ended

Private Sub Class_Initialize()
    Set mBug = New Debugger
    Set mJob = New MakeJob
    Set mParts = New Collection
    Set mMade = New Collection
    Set mGone = New Collection
    mJob.Purpose = "make"
    mOpened = vbLf
End Sub

Public Property Get State() As DeskState
    If mJob.Runs Then
        State = dskCompiling
    ElseIf mBug.State = dbgRunning Then
        State = dskRunning
    ElseIf mBug.State = dbgBreak Then
        State = dskBreak
    End If
End Property

Public Property Get Project() As ProjectDoc
    Set Project = mProject
End Property

' The compiler works for Make: it has the texts as they were, and they can change meanwhile.
Public Property Get IsMaking() As Boolean
    IsMaking = (mJob.Runs And Not mStarts And Not mPatching)
End Property

' ---------------------------------------------------------------- compiling

' F5 in design mode: compiles all of it, then starts it.
Public Sub Start(ByVal StepInto As Boolean)
    Dim q As ProjectDoc
    If State <> dskDesign Then Exit Sub
    If Work.Startup Is Nothing Then Exit Sub
    Set mProject = Work.Startup
    If LCase$(mProject.Setting("Type")) <> "exe" And LCase$(mProject.Setting("Type")) <> "oleexe" Then
        MsgBox "Only a program can be started: " & mProject.Name & " is a component. Choose another project of the group as the one to start (the menu of the Project window).", vbExclamation, IDE_NAME
        Exit Sub
    End If
    If mProject.IsBare Then
        MsgBox mProject.Name & " is a program without an operating system (Bare=Yes): it cannot be debugged, nor started here. Use Make on the File menu, and start what it makes on a machine or in a virtual one.", vbExclamation, IDE_NAME
        Exit Sub
    End If
    Set mToDoc = Nothing
    mInto = StepInto
    mStarts = True
    mSaid = ""
    Set mParts = New Collection
    For Each q In ComponentsOf(mProject)
        AddPart q
    Next
    AddPart mProject
    mFile = mParts(mParts.Count).File
    MainWindow.ClearImmediate
    LetMadeGo
    mBegan = Timer
    BeginPart 1
End Sub

Private Sub LetMadeGo()
    Dim r As RunPart
    For Each r In mMade
        mGone.Add r.File
        mGone.Add r.Edit
    Next
    Set mMade = New Collection
End Sub

' Project runs. (VB6 runs the components of a group in its own process.)
Private Sub AddPart(ByVal Project As ProjectDoc)
    Dim r As RunPart, folder As String, k As Long
    For k = 1 To mMade.Count
        Set r = mMade(k)
        If r.Project Is Project And FileExists(r.File) Then
            r.KnownAs = ComponentFile(Project)
            If r.Stamp = r.StampNow(StampsBefore()) Then mMade.Remove k: mParts.Add r: Exit Sub
        End If
    Next
    Set r = New RunPart
    Set r.Project = Project
    If Not Project Is mProject Then r.KnownAs = ComponentFile(Project)
    folder = Project.Folder
    If Not CanWrite(folder) Then folder = StateFolder()
    For k = 1 To 99
        r.File = JoinPath(folder, Project.Name & ".debug" & IIf(k = 1, "", CStr(k)))
        If PathSeparator() = "/" Then r.File = r.File & IIf(r.KnownAs = "", "", ".so") Else r.File = r.File & IIf(r.KnownAs = "", ".exe", Right$(r.KnownAs, 4))
        ' (two IDEs with the same project)
        If Not IsMadeByOther(r.File) Then Exit For
    Next
    r.Edit = NewEditFolder(mParts.Count + 1)
    NoteMade r.File, False
    mParts.Add r
End Sub

' What the components are made of that come before the next one.
Private Function StampsBefore() As String
    Dim r As RunPart
    For Each r In mParts
        StampsBefore = StampsBefore & r.Row(False) & r.Stamp
    Next
End Function

' (that of a program that ended just now may not be gone yet)
Private Function NewEditFolder(ByVal First As Long) As String
    Dim n As Long, r As RunPart
    For n = First To 999
        NewEditFolder = JoinPath(StateFolder(), "edit-" & ProcessId() & "-" & n)
        For Each r In mParts
            If r.Edit = NewEditFolder Then Exit For
        Next
        If r Is Nothing Then
            For Each r In mMade
                If r.Edit = NewEditFolder Then Exit For
            Next
        End If
        If r Is Nothing Then
            If FolderExists(NewEditFolder) Then RemoveTree NewEditFolder
            If Not FolderExists(NewEditFolder) Then Exit Function
        End If
    Next
End Function

Private Function PartOf(ByVal Project As ProjectDoc) As RunPart
    Dim r As RunPart
    For Each r In mParts
        If r.Project Is Project Then Set PartOf = r: Exit Function
    Next
End Function

Private Function PartRows(ByVal OnlyFiles As Boolean) As String
    Dim r As RunPart
    For Each r In mParts
        PartRows = PartRows & r.Row(OnlyFiles)
    Next
End Function

' What was made for this run can go, but for the components that may serve again.
Private Sub LetPartsGo()
    Dim r As RunPart
    For Each r In mParts
        If r.Stamp = "" Then
            mGone.Add r.File
            mGone.Add r.Edit
        Else
            mMade.Add r
        End If
    Next
End Sub

Private Sub BeginPart(ByVal Index As Long)
    Dim problem As String, before As String, k As Long
    Do While mParts(Index).Stamp <> ""
        Index = Index + 1
    Loop
    Set mNow = mParts(Index)
    For k = 1 To Index - 1: before = before & mParts(k).Row(False) & mParts(k).Stamp: Next
    mStamp = mNow.StampNow(before)
    mNow.Hold
    problem = mJob.Begin(Work, mNow.Project, mNow.File, PathSeparator() = "/", "-edit """ & mNow.Edit & """", , , PartRows(False))
    If problem <> "" Then LetPartsGo: MsgBox problem, vbExclamation, IDE_NAME: Exit Sub
    MainWindow.StateChanged
    mShown = Int(Abs(Timer - mBegan))
    SayCompiling
End Sub

Private Function CanWrite(ByVal Folder As String) As Boolean
    Dim f As Integer, p As String
    On Error GoTo Failed
    p = JoinPath(Folder, "ube-" & ProcessId() & ".tmp")
    f = FreeFile
    Open p For Output As #f
    Close #f
    Kill p
    CanWrite = True
Failed:
End Function

Public Sub Make(ByVal Project As ProjectDoc, ByVal Output As String, ByVal ForLinux As Boolean)
    Dim problem As String
    If State <> dskDesign Then Exit Sub
    Set mProject = Project
    mStarts = False
    mSaid = ""
    mOutput = Output
    mBegan = Timer
    NotePlaces mProject
    problem = mJob.Begin(Work, mProject, Output, ForLinux, "")
    If problem <> "" Then MsgBox problem, vbExclamation, IDE_NAME: Exit Sub
    MainWindow.StateChanged
    mShown = 0
    SayCompiling
End Sub

Private Sub SayCompiling()
    Dim what As String
    If mPatching Then
        what = "the changes"
    ElseIf mStarts Then
        what = mNow.Project.Name
    Else
        what = mProject.Name
    End If
    MainWindow.Say "Compiling " & what & "...  " & IIf(mShown > 0, mShown & " s  ", "") & "(Ctrl+Break or a click here cancels)"
End Sub

Public Sub CancelMake()
    If Not mJob.Runs Then Exit Sub
    mJob.Cancel
    StopOthers
    If mPatching Then
        mPatching = False
        mTrying = False
        If mFresh <> "" Then mGone.Add mFresh: mFresh = ""
        MainWindow.StateChanged
        MainWindow.Say "Compiling the changes was cancelled: the program is still stopped."
        Exit Sub
    End If
    mAgain = False
    If mStarts Then LetPartsGo
    MainWindow.StateChanged
    MainWindow.Say "Compiling was cancelled."
End Sub

Private Sub Made(ByVal Said As String, ByVal Code As Long)
    Dim n As Long, k As Long, args As String
    mSaid = mSaid & Said
    If mStarts And Code = 0 Then
        NoteMade mNow.File, True
        If Not mNow Is mParts(mParts.Count) Then
            For k = 1 To mParts.Count
                If mParts(k) Is mNow Then
                    mNow.Stamp = mStamp
                    BeginPart k + 1
                    Exit Sub
                End If
            Next
        End If
    End If
    n = MainWindow.TakeMessages(mSaid, True, mProject, IIf(Code = 0, mProject.Name & ": no errors", ""))
    If Code <> 0 Then
        If mStarts Then LetPartsGo
        MainWindow.StateChanged
        If n = 0 Then MainWindow.TakeMessages "ubec: error: the compiler ended with the code " & Code, True, mProject: n = 1
        MainWindow.Say "Not compiled: " & IIf(MainWindow.MistakeAtLarge <> "", MainWindow.MistakeAtLarge, n & IIf(n = 1, " error.", " errors."))
        MainWindow.FirstMistake
        Exit Sub
    End If
    If Not mStarts Then
        MainWindow.StateChanged
        MainWindow.Say "Made " & mOutput & " in " & Format$(Timer - mBegan, "0.0") & " s."
        Exit Sub
    End If
    mPrograms = mPrograms + 1
    For k = 1 To mParts.Count
        mParts(k).DeclaresFile = JoinPath(JoinPath(mParts(k).Edit, "0"), "declares.txt")
        mParts(k).KeepHeld
    Next
    SetBreakpoints
    ProgramIsOn = True
    mBug.Components = PartRows(True)
    mBug.ErrorTrapping = OptTrap
    args = mProject.Setting("Command32")
    mFrame = 0
    mStarted = Timer
    If mBug.Start(mFile, args, mProject.Folder, mInto) Then
        MainWindow.Say "Running."
    Else
        ProgramIsOn = False
        LetPartsGo
        MsgBox mFile & " cannot be started.", vbExclamation, IDE_NAME
    End If
    MainWindow.StateChanged
End Sub

' The program's breakpoints are where the marks are, as far as it has those lines.
Private Sub SetBreakpoints()
    Dim d As ModuleDoc, k As Long, r As RunPart, there As Long
    mBug.ClearBreakpoints
    For Each r In mParts
        For Each d In r.Project.Docs
            If Not d.Buffer Is Nothing Then
                For k = 0 To d.Buffer.Count - 1
                    If (d.Buffer.Mark(k) And 2) <> 0 Then
                        there = d.Buffer.LineThere(k)
                        If there > 0 Then mBug.SetBreakpoint d.Name, there, True, FileFor(d)
                    End If
                Next
            End If
        Next
    Next
End Sub

' The file of Doc for the engine: with components two modules may have the same name.
Private Function FileFor(ByVal Doc As ModuleDoc) As String
    If mParts.Count > 1 And Doc.CopyOf = "" Then FileFor = Doc.PlaceForCompiler
End Function

' The module that the engine calls ModuleName, of the file File.
Private Function DocOf(ByVal ModuleName As String, ByVal File As String) As ModuleDoc
    Dim k As Long, d As ModuleDoc, r As RunPart
    If mParts.Count > 1 And File <> "" Then
        For k = mParts.Count To 1 Step -1
            Set r = mParts(k)
            For Each d In r.Project.Docs
                If d.CopyOf = "" Then If SamePlace(d.PlaceForCompiler, File) Then Set DocOf = d: Exit Function
            Next
        Next
    End If
    For k = mParts.Count To 1 Step -1
        Set r = mParts(k)
        Set DocOf = Work.DocNamed(r.Project, ModuleName, True)
        If Not DocOf Is Nothing Then Exit Function
    Next
End Function

' ---------------------------------------------------------------- changed code (ide/DESIGN.md "Changing code in break mode")

' The program that is on is made from Doc.
Public Function IsOf(ByVal Doc As ModuleDoc) As Boolean
    If mBug.State = dbgNotRunning Or Doc Is Nothing Then Exit Function
    IsOf = Not PartOf(Doc.Project) Is Nothing
End Function

' What the program that is on has of the declarations of Project, for the check (Checker.CheckBegin); "": none is on, or it is not made of it.
Public Function DeclaresOf(ByVal Project As ProjectDoc) As String
    Dim r As RunPart
    If mBug.State = dbgNotRunning Then Exit Function
    Set r = PartOf(Project)
    If Not r Is Nothing Then DeclaresOf = r.Declares
End Function

' Another number when the program has other declarations than before.
Public Property Get ProgramNo() As Long
    ProgramNo = mPrograms
End Property

' A procedure ("module.name" in small letters) is on a call stack.
Public Function IsRunning(ByVal Doc As ModuleDoc, ByVal Procedure As String) As Boolean
    IsRunning = InStr(RunningIn(Doc), "|" & Mid$(Procedure, InStr(Procedure, ".") + 1) & "|") > 0
End Function

' There is code that the program does not have.
Private Function HasChanges() As Boolean
    HasChanges = Not FirstChanged() Is Nothing
End Function

Private Function FirstChanged() As RunPart
    Dim r As RunPart
    For Each r In mParts
        If r.IsChanged Then Set FirstChanged = r: Exit Function
    Next
End Function

' Where Part lies in the program, for the compiler; Source: a file of it that the engine knows. "": the program has not loaded it, or is not made for changes.
Private Function BasesOf(ByVal Part As RunPart, ByRef Source As String) As String
    Dim d As ModuleDoc
    Source = ""
    If mParts.Count = 1 Then BasesOf = mBug.PatchBases(): Exit Function
    For Each d In Part.Project.Docs
        If d.CopyOf = "" Then
            Source = d.PlaceForCompiler
            BasesOf = mBug.PatchBases(Source)
            If BasesOf <> "" Then Exit Function
        End If
    Next
End Function

' The program is to go on with How. True: there is changed code, which the compiler makes first; then the command is carried out.
Private Function Waits(ByVal How As String, ByVal Doc As ModuleDoc, ByVal Line As Long, ByVal Text As String) As Boolean
    Dim problem As String, at As String, source As String
    Set mNow = FirstChanged()
    If mNow Is Nothing Then Exit Function
    Waits = True
    mThen = How: Set mThenDoc = Doc: mThenLine = Line: mThenText = Text
    mBegan = Timer
    at = BasesOf(mNow, source)
    ' (a component that is not loaded yet has no address: any will do to find out whether its users can go on)
    mTrying = (at = "" And mNow.KnownAs <> "")
    If mTrying Then at = "4294967296"
    If mNow.Ahead Is Nothing Then
        mNow.Hold
        problem = mJob.Begin(Work, mNow.Project, mNow.File, PathSeparator() = "/", PatchOptions(mNow, at), , mNow.Moves, PartRows(False))
        If problem <> "" Then MsgBox problem, vbExclamation, IDE_NAME: Exit Function
        BeginOthers
    Else
        mJob.Tidy
        Set mJob = mNow.Ahead
        Set mNow.Ahead = Nothing
    End If
    mPatching = True
    mFresh = ""
    mShown = 0
    MainWindow.StateChanged
    SayCompiling
End Function

Private Function PatchOptions(ByVal Part As RunPart, ByVal At As String) As String
    PatchOptions = "-edit """ & Part.Edit & """ -patch " & At
End Function

' Several parts have changes: each has a compiler, all at the same time. What they say is taken one after another (Patched, Waits).
Private Sub BeginOthers()
    Dim r As RunPart, at As String, source As String, k As Long
    For Each r In mParts
        k = k + 1
        If Not r Is mNow And r.Ahead Is Nothing Then
            If r.IsChanged Then
                at = BasesOf(r, source)
                If at <> "" Then
                    Set r.Ahead = New MakeJob
                    r.Ahead.Purpose = "make" & k
                    r.Hold
                    ' (if it cannot be started, that is said when its turn comes)
                    If r.Ahead.Begin(Work, r.Project, r.File, PathSeparator() = "/", PatchOptions(r, at), , r.Moves, PartRows(False)) <> "" Then Set r.Ahead = Nothing
                End If
            End If
        End If
    Next
End Sub

' What they make is not wanted any more: the texts are to be others.
Private Sub StopOthers()
    Dim r As RunPart
    For Each r In mParts
        If Not r.Ahead Is Nothing Then
            If r.Ahead.Runs Then r.Ahead.Cancel: r.Ahead.Tidy
            Set r.Ahead = Nothing
        End If
    Next
End Sub

' The compiler has made the changes, or says why not.
Private Sub Patched(ByVal Said As String, ByVal Code As Long)
    Dim rows() As String, k As Long, why As String, n As Long, p As Long, source As String, began As Double
    Const NOT_SO As String = "the running program cannot be changed: "
    If mTrying And Code = 0 Then
        mTrying = False
        mFresh = NewEditFolder(mParts.Count + 1)
        mNow.Hold
        why = mJob.Begin(Work, mNow.Project, mNow.File, PathSeparator() = "/", "-edit """ & mFresh & """", , , PartRows(False))
        If why = "" Then Exit Sub
    ElseIf mFresh <> "" Then
        If Code = 0 Then
            mGone.Add mNow.Edit
            mNow.Edit = mFresh
            mNow.DeclaresFile = JoinPath(JoinPath(mFresh, "0"), "declares.txt")
        Else
            mGone.Add mFresh
        End If
        mFresh = ""
    End If
    mTrying = False
    mPatching = False
    MainWindow.StateChanged
    n = MainWindow.TakeMessages(Said, True, mNow.Project, IIf(Code = 0, "The changes of " & mNow.Project.Name & ": no errors", ""))
    rows = Split(Replace(Said, vbCr, ""), vbLf)
    For k = 0 To UBound(rows)
        p = InStr(rows(k), NOT_SO)
        If p > 0 Then why = Mid$(rows(k), p + Len(NOT_SO))
        If Code = 0 And Left$(rows(k), 6) = "patch " And rows(k) <> "patch none" Then
            If BasesOf(mNow, source) <> "" Then
                why = mBug.ApplyPatch(Mid$(rows(k), 7), source)
                If why = "" Then mNow.DeclaresFile = JoinPath(FolderPart(Mid$(rows(k), 7)), "declares.txt")
            End If
        End If
    Next
    If Code <> 0 Then StopOthers
    If Code <> 0 And why = "" Then
        ' mistakes in the code
        If n = 0 Then MainWindow.TakeMessages "ubec: error: the compiler ended with the code " & Code, True, mNow.Project: n = 1
        If mThen = "line" Then
            MainWindow.PrintImmediate "(the changed code has mistakes: this ran the code as it was before)", True
            Execute1 mThenText
            Exit Sub
        End If
        MainWindow.Say "Not compiled, the program is still stopped: " & IIf(MainWindow.MistakeAtLarge <> "", MainWindow.MistakeAtLarge, n & IIf(n = 1, " error.", " errors."))
        MainWindow.FirstMistake
        Exit Sub
    End If
    If why <> "" Then
        If mThen = "line" Then
            MainWindow.PrintImmediate "(the changes need a restart, " & why & ": this ran the code as it was before)", True
            Execute1 mThenText
            Exit Sub
        End If
        StopOthers
        MainWindow.Say "The changes need a restart: " & why & "."
        Select Case MainWindow.AskChange(why)
        Case 1: Restart: Exit Sub
        Case 2
            mNow.PutBack
            MainWindow.TextsPutBack
            ' (a place that is named by its line was one of the changed text)
            If mThen = "runto" Or mThen = "setnext" Then ShowPlace: MainWindow.Say "The code is as the program has it. Undo (Ctrl+Z) brings the changes back.": Exit Sub
        Case Else: ShowPlace: Exit Sub
        End Select
    End If
    If why = "" Then mNow.KeepHeld: mPrograms = mPrograms + 1
    mNow.Stamp = ""
    ' (another component, or the program, may have changes too)
    began = mBegan
    If Waits(mThen, mThenDoc, mThenLine, mThenText) Then mBegan = began: Exit Sub
    SetBreakpoints
    Select Case mThen
    Case "runto": RunTo mThenDoc, mThenLine
    Case "setnext": SetNext mThenDoc, mThenLine
    Case "line": Execute1 mThenText
    Case Else: GoOn mThen
    End Select
End Sub

' The procedures of a module that are on a call stack: |name|name|, in small letters.
Private Function RunningIn(ByVal Doc As ModuleDoc) As String
    Dim t() As String, rows() As String, w() As String, k As Long, j As Long
    If State <> dskBreak Then Exit Function
    t = Split(mBug.Threads, vbLf)
    RunningIn = "|"
    For k = 0 To UBound(t)
        If t(k) <> "" Then
            rows = Split(mBug.CallFiles(Val(Split(t(k), vbTab)(0))), vbLf)
            For j = 0 To UBound(rows)
                w = Split(rows(j) & String$(5, vbTab), vbTab)
                If w(1) <> "" And LCase$(w(0)) = LCase$(Doc.Name) Then If DocOf(w(0), w(4)) Is Doc Then RunningIn = RunningIn & LCase$(w(1)) & "|"
            Next
        End If
    Next
End Function

' (Before the IDE ends.)
Public Sub Tidy()
    mJob.Tidy
    LetMadeGo
    Set mGone = GoneStill()
End Sub

' Deletes what is not needed any more; what is still in use comes again.
Private Function GoneStill() As Collection
    Dim v As Variant
    Set GoneStill = New Collection
    On Error Resume Next
    For Each v In mGone
        If FolderExists(CStr(v)) Then
            RemoveTree CStr(v)
            If FolderExists(CStr(v)) Then GoneStill.Add v
        ElseIf FileExists(CStr(v)) Then
            Kill CStr(v)
            If FileExists(CStr(v)) Then GoneStill.Add v Else ForgetMade CStr(v)
        Else
            ForgetMade CStr(v)
        End If
    Next
End Function

' From the main window's Timer. True: something happened.
Public Function Tick() As Boolean
    Dim said As String, code As Long, k As Long
    If mJob.Runs Then
        ' (a program that waits for its changes can be ended from outside)
        If mPatching Then mBug.Poll: If Not mJob.Runs Then Exit Function
        If mJob.Done(said, code) Then
            If mPatching Then Patched said, code Else Made said, code
            Tick = True
        ElseIf Int(Abs(Timer - mBegan)) <> mShown Then
            mShown = Int(Abs(Timer - mBegan))
            SayCompiling
        End If
        Exit Function
    End If
    mJob.Tidy
    If mBug.State <> dbgNotRunning Then
        Do While mBug.Poll()
            Tick = True
            k = k + 1
            If k > 200 Then Exit Do
        Loop
    ElseIf mGone.Count > 0 Then
        Set mGone = GoneStill()
    End If
End Function

' ---------------------------------------------------------------- the commands

Public Sub GoOn(ByVal How As String)
    If State = dskDesign Then
        If How = "go" Or How = "into" Or How = "over" Then Start How <> "go"
        Exit Sub
    End If
    If State <> dskBreak Then Exit Sub
    If Waits(How, Nothing, 0, "") Then Exit Sub
    MainWindow.LeaveBreak
    Select Case How
    Case "go": mBug.Continue
    Case "into": mBug.StepInto
    Case "over": mBug.StepOver
    Case "out": mBug.StepOut
    End Select
    MainWindow.StateChanged
End Sub

Public Sub RunTo(ByVal Doc As ModuleDoc, ByVal Line As Long)
    If State = dskDesign Then
        Start True
        If State = dskCompiling Then Set mToDoc = Doc: mToLine = Line
        Exit Sub
    End If
    If State <> dskBreak Then Exit Sub
    If Waits("runto", Doc, Line, "") Then Exit Sub
    If Not mBug.RunTo(Doc.Name, Doc.Buffer.FileLine(Line), FileFor(Doc)) Then
        MsgBox "There is no statement in this line.", vbExclamation, IDE_NAME
        Exit Sub
    End If
    MainWindow.LeaveBreak
    MainWindow.StateChanged
End Sub

Public Sub SetNext(ByVal Doc As ModuleDoc, ByVal Line As Long)
    Dim s As String
    If State <> dskBreak Then Exit Sub
    If Waits("setnext", Doc, Line, "") Then Exit Sub
    If Not DocOf(mBug.Module, mBug.SourceFile) Is Doc Then s = "The next statement must be in the procedure that runs." Else s = mBug.SetNext(Doc.Buffer.FileLine(Line))
    If s <> "" Then MsgBox s, vbExclamation, IDE_NAME Else ShowPlace
End Sub

Public Sub BreakNow()
    If State = dskCompiling Then CancelMake Else If State = dskRunning Then mBug.Break
End Sub

Public Sub EndRun()
    If mPatching Then CancelMake
    If State = dskCompiling Then
        CancelMake
    ElseIf State = dskRunning Or State = dskBreak Then
        MainWindow.LeaveBreak
        mEnding = True
        mBug.EndProgram
        MainWindow.StateChanged
    End If
End Sub

Public Sub Restart()
    If State = dskDesign Then Start False: Exit Sub
    If mPatching Then CancelMake
    If State = dskCompiling Then Exit Sub
    mAgain = True
    EndRun
End Sub

' Ends the program and waits for that (before the IDE closes, or for a change in the code).
Public Sub EndAndWait()
    Dim k As Long
    If mPatching Then CancelMake
    If State = dskCompiling Then CancelMake: Exit Sub
    If State = dskDesign Then Exit Sub
    EndRun
    For k = 1 To 100
        mBug.Poll
        If mBug.State = dbgNotRunning Then Exit For
        If k = 40 And mBug.State = dbgRunning Then mBug.EndProgram
        PortSleep 20
    Next
End Sub

' A breakpoint was set or taken away. False: the line has no statement. (In changed code the mark stays: it is set when the program takes the changes.)
Public Function Breakpoint(ByVal Doc As ModuleDoc, ByVal Line As Long, ByVal IsOn As Boolean) As Boolean
    Dim there As Long
    Breakpoint = True
    If mBug.State = dbgNotRunning Then Exit Function
    If PartOf(Doc.Project) Is Nothing Then Exit Function
    there = Doc.Buffer.LineThere(Line)
    If there > 0 Then Breakpoint = mBug.SetBreakpoint(Doc.Name, there, IsOn, FileFor(Doc))
    If Doc.Buffer.IsOther Then Breakpoint = True
End Function

Public Sub ForgetBreakpoints()
    mBug.ClearBreakpoints
End Sub

' ---------------------------------------------------------------- what the engine says

Private Sub mBug_Stopped(ByVal Reason As String)
    Dim choice As Long, d As ModuleDoc
    mFrame = 0
    If Not mToDoc Is Nothing Then
        Set d = mToDoc
        Set mToDoc = Nothing
        If Reason = "step" Then If mBug.RunTo(d.Name, d.Buffer.LineThere(mToLine), FileFor(d)) Then Exit Sub
        MainWindow.Say "There is no statement in the line of the cursor."
    End If
    MainWindow.ComeUp
    If Abs(Timer - mStarted) < 5 Then MainWindow.StayUp
    MainWindow.StateChanged
    ShowPlace
    ' (in a long stack another call may have been looked at, far below)
    If MainWindow.CallList.Count > 0 Then MainWindow.CallList.Chosen = 0
    Select Case Reason
    Case "error"
        MainWindow.Say "Run-time error " & mBug.ErrorNumber & ": " & mBug.ErrorText
        choice = MainWindow.AskError(mBug.ErrorNumber, mBug.ErrorText)
        If choice = 1 Then EndRun: Exit Sub
    Case "watch": MainWindow.Say "Stopped by a watch."
    Case "breakpoint": MainWindow.Say "Stopped at a breakpoint."
    Case "stop": MainWindow.Say "Stopped at Stop."
    Case "assert": MainWindow.Say "Stopped: Debug.Assert found something that is not true."
    Case Else: MainWindow.Say "Break mode."
    End Select
End Sub

Private Sub mBug_Resumed()
    MainWindow.LeaveBreak
    MainWindow.StateChanged
    If mBug.IsOwing Then MainWindow.Say "A value takes long: the program runs until it is there. End ends the program."
End Sub

Private Sub mBug_Printed(ByVal Text As String)
    MainWindow.PrintImmediate Text, False
End Sub

' A value of Watches is there that was worked out while the user went on.
Private Sub mBug_Known()
    If State = dskBreak Then FillWatches
End Sub

Private Sub mBug_ValueCame()
    MainWindow.StateChanged
    MainWindow.Say "Break mode."
    ShowPlace
End Sub

Private Sub mBug_Answered(ByVal Text As String)
    If Text <> "" Then MainWindow.PrintImmediate Text, True
    MainWindow.StateChanged
    MainWindow.Say "Break mode."
    ShowPlace
End Sub

Private Sub mBug_Ended(ByVal ExitCode As Long)
    ' (it was ended from outside while the compiler worked for it)
    If mPatching Then mJob.Cancel: mPatching = False
    StopOthers
    ProgramIsOn = False
    LetPartsGo
    MainWindow.LeaveBreak
    MainWindow.StateChanged
    MainWindow.Say IIf(ExitCode = 0 Or mEnding, "The program has ended.", "The program has ended with the code " & ExitCode & ".")
    mEnding = False
    If mAgain Then mAgain = False: Start False
End Sub

' ---------------------------------------------------------------- break mode's windows

' Shows the statement that runs next, or the call in the chosen procedure of the stack, and all panes.
Public Sub ShowPlace()
    Dim w() As String, rows() As String, d As ModuleDoc, k As Long
    If State <> dskBreak Then Exit Sub
    FillPanes
    If mFrame = 0 Then
        Set d = DocOf(mBug.Module, mBug.SourceFile)
        MainWindow.ShowRunning d, mBug.Line, True
    Else
        rows = Split(mBug.CallFiles, vbLf)
        For k = 0 To UBound(rows)
            w = Split(rows(k) & String$(5, vbTab), vbTab)
            If w(1) <> "" And FrameOf(w, k) = mFrame Then Exit For
        Next
        Set d = DocOf(w(0), w(4))
        MainWindow.ShowRunning d, Val(w(2)), False
    End If
End Sub

Public Sub FillPanes()
    FillCalls
    FillLocals
    FillWatches
End Sub

' The number of the call in row K of Debugger.CallFiles: after those that are left out a row says it itself.
Private Function FrameOf(W() As String, ByVal K As Long) As Long
    If W(5) <> "" Then FrameOf = Val(W(5)) Else FrameOf = K
End Function

' The row for the calls that are left out. (Nothing happens when it is clicked.)
Private Function LeftOut(W() As String) As String
    LeftOut = "(" & W(3) & " more calls)" & vbTab
End Function

Private Sub FillCalls()
    Dim rows() As String, w() As String, k As Long, n As Long, t() As String, j As Long, v() As String, p As ListPane
    Set p = MainWindow.CallList
    p.BeginRows
    rows = Split(mBug.CallFiles, vbLf)
    For k = 0 To UBound(rows)
        w = Split(rows(k) & String$(5, vbTab), vbTab)
        If w(1) <> "" Then
            n = FrameOf(w, k)
            p.AddRow w(0) & "." & w(1) & vbTab & LineShown(w(0), Val(w(2)), w(4)), 0, 0, IIf(n = mFrame, "arrow", " "), "f" & n
        ElseIf Val(w(3)) > 0 Then
            p.AddRow LeftOut(w), 0, 0, " ", ""
        End If
    Next
    ' the other threads
    t = Split(mBug.Threads, vbLf)
    If UBound(t) > 1 Then
        For k = 0 To UBound(t)
            v = Split(t(k) & String$(5, vbTab), vbTab)
            If v(0) <> "" And v(1) <> "1" Then
                rows = Split(mBug.CallFiles(Val(v(0))) & vbLf, vbLf)
                w = Split(rows(0) & String$(5, vbTab), vbTab)
                p.AddRow "Thread " & v(0) & ": " & v(2) & "." & v(3) & vbTab & LineShown(v(2), Val(v(4)), w(4)), 0, IIf(IsOpen("thread " & v(0)), 2, 1), "", "t" & v(0)
                If IsOpen("thread " & v(0)) Then
                    For j = 0 To UBound(rows)
                        w = Split(rows(j) & String$(5, vbTab), vbTab)
                        If w(1) <> "" Then
                            p.AddRow w(0) & "." & w(1) & vbTab & LineShown(w(0), Val(w(2)), w(4)), 1, 0, "", "x" & v(0) & "." & j
                        ElseIf Val(w(3)) > 0 Then
                            p.AddRow LeftOut(w), 1, 0, "", ""
                        End If
                    Next
                End If
            End If
        Next
    End If
    p.EndRows
End Sub

' The line as the editor counts it.
Private Function LineShown(ByVal ModuleName As String, ByVal FileLine As Long, ByVal File As String) As String
    Dim d As ModuleDoc
    Set d = DocOf(ModuleName, File)
    If d Is Nothing Or FileLine <= 0 Then Exit Function
    If d.OpenText() = "" Then LineShown = CStr(d.Buffer.LineShown(FileLine) + 1)
End Function

Private Function IsOpen(ByVal What As String) As Boolean
    IsOpen = InStr(mOpened, vbLf & What & vbLf) > 0
End Function

Private Sub Toggle(ByVal What As String)
    If IsOpen(What) Then mOpened = Replace(mOpened, vbLf & What & vbLf, vbLf) Else mOpened = mOpened & What & vbLf
End Sub

Private Sub FillLocals()
    Dim rows() As String, k As Long, p As ListPane
    Set p = MainWindow.LocalList
    p.BeginRows
    rows = Split(mBug.Locals(mFrame), vbLf)
    For k = 0 To UBound(rows)
        AddVariable p, rows(k), 0, "", ""
    Next
    p.EndRows
End Sub

' A row of Locals or Members, and those inside it when it is open. Parent: what Members of the row above wants.
Private Sub AddVariable(ByVal Pane As ListPane, ByVal Row As String, ByVal Level As Long, ByVal Parent As String, ByVal Before As String)
    Dim w() As String, inner() As String, k As Long, expr As String
    If Row = "" Then Exit Sub
    w = Split(Row & String$(5, vbTab), vbTab)
    If w(0) = "..." And w(3) = "2" Then
        ' more than one screen of them: the next ones when it is opened
        If IsOpen(Parent & "@" & w(4)) Then
            inner = Split(mBug.Members(Parent, mFrame, Val(w(4))), vbLf)
            For k = 0 To UBound(inner)
                AddVariable Pane, inner(k), Level, Parent, Before
            Next
        Else
            Pane.AddRow "..." & vbTab & "(more)" & vbTab, Level, 1, "", "m" & Parent & "@" & w(4)
        End If
        Exit Sub
    End If
    expr = mBug.Plain(w(4))
    Pane.AddRow mBug.Plain(w(0)) & vbTab & Replace(Replace(mBug.Plain(w(1)), vbTab, " "), vbLf, " ") & vbTab & mBug.Plain(w(2)), Level, IIf(w(3) = "1", IIf(IsOpen(Before & expr), 2, 1), 0), "", "v" & Before & expr
    If w(3) = "1" And IsOpen(Before & expr) And Level < 40 Then
        inner = Split(mBug.Members(expr, mFrame), vbLf)
        For k = 0 To UBound(inner)
            AddVariable Pane, inner(k), Level + 1, expr, Before
        Next
    End If
End Sub

Public Sub FillWatches()
    Dim rows() As String, w() As String, k As Long, p As ListPane, inner() As String, j As Long, key As String
    Set p = MainWindow.WatchList
    p.BeginRows
    rows = Split(mBug.Watches(mFrame), vbLf)
    For k = 0 To UBound(rows)
        w = Split(rows(k) & String$(8, vbTab), vbTab)
        If w(0) <> "" Then
            key = "#" & w(0) & "#"
            p.AddRow mBug.Plain(w(4)) & vbTab & Replace(mBug.Plain(w(5)), vbLf, " ") & vbTab & mBug.Plain(w(6)) & vbTab & ContextShown(w(2), w(3)), 0, IIf(w(7) = "1", IIf(IsOpen(key), 2, 1), 0), _
                IIf(w(1) = "0", "", IIf(w(1) = "1", "break", "pause")), "w" & w(0)
            If w(7) = "1" And IsOpen(key) Then
                inner = Split(mBug.Members(mBug.Plain(w(4)), mFrame), vbLf)
                For j = 0 To UBound(inner)
                    AddVariable p, inner(j), 1, mBug.Plain(w(4)), key
                Next
            End If
        End If
    Next
    p.EndRows
End Sub

Private Function ContextShown(ByVal ModuleName As String, ByVal ProcName As String) As String
    If ModuleName = "*" Then ContextShown = "(all)" Else ContextShown = ModuleName & IIf(ProcName = "*", "", "." & ProcName)
End Function

' The box with + or - of a row in one of the three panes.
Public Sub Toggled(ByVal Key As String)
    If State <> dskBreak Then Exit Sub
    Select Case Left$(Key, 1)
    Case "t": Toggle "thread " & Mid$(Key, 2)
    Case "w": Toggle "#" & Mid$(Key, 2) & "#"
    Case "v", "m": Toggle Mid$(Key, 2)
    End Select
    FillPanes
End Sub

Public Sub PickFrame(ByVal Key As String)
    If State <> dskBreak Or Left$(Key, 1) <> "f" Then Exit Sub
    mFrame = Val(Mid$(Key, 2))
    ShowPlace
End Sub

' Another value for a variable, written as in code.
Public Sub PutValue(ByVal Key As String, ByVal Text As String)
    Dim e As String, s As String, held As Boolean, p As Long
    If State <> dskBreak Then Exit Sub
    e = Mid$(Key, 2)
    If Left$(e, 1) = "#" Then p = InStr(2, e, "#"): e = Mid$(e, p + 1)
    s = mBug.Execute(e & " = " & Text, mFrame, held, PATIENCE)
    If s <> "" Then MsgBox s, vbExclamation, IDE_NAME
    If held Then RunsOn Else If State = dskBreak Then FillPanes
End Sub

' A line of the Immediate window.
Public Sub Execute(ByVal Text As String)
    If Trim$(Text) = "" Then Exit Sub
    If State <> dskBreak Then
        MainWindow.PrintImmediate "(a line here runs while the program is in break mode)", True
        Exit Sub
    End If
    ' (only a line that calls the project's code needs the changes)
    If CallsCode(Text) Then If Waits("line", Nothing, 0, Text) Then Exit Sub
    Execute1 Text
End Sub

Private Function CallsCode(ByVal Text As String) As Boolean
    Dim p() As Piece, n As Long, k As Long, d As ModuleDoc, j As Long, names As String, nm As String, r As RunPart
    If Not HasChanges() Then Exit Function
    n = Pieces(Text, p)
    names = " "
    For k = 0 To n - 1
        If p(k).Kind = PC_NAME Then names = names & LCase$(Mid$(Text, p(k).At, p(k).Size)) & " "
    Next
    For Each r In mParts
        For Each d In r.Project.Docs
            If Not d.Buffer Is Nothing Then
                For j = 0 To d.Buffer.Count - 1
                    If ProcStart(d.Buffer.Item(j), nm) <> "" Then If InStr(names, " " & LCase$(nm) & " ") > 0 Then CallsCode = True: Exit Function
                Next
            End If
        Next
    Next
End Function

Private Sub Execute1(ByVal Text As String)
    Dim s As String, held As Boolean
    s = mBug.Execute(Text, mFrame, held, PATIENCE)
    If s <> "" Then MainWindow.PrintImmediate s, True
    If held Then RunsOn Else If State = dskBreak Then FillPanes
End Sub

' What was asked for is not done yet: unless a breakpoint has stopped it, the program runs until then.
Private Sub RunsOn()
    If State <> dskRunning Then Exit Sub
    MainWindow.LeaveBreak
    MainWindow.StateChanged
    MainWindow.Say "The line runs. Break (Ctrl+Break) stops it, End ends the program."
End Sub

' "name = value" for the tip at the mouse, "" when it has none.
Public Function ValueTip(ByVal Expression As String) As String
    Dim r As String, w() As String
    If State <> dskBreak Or Expression = "" Then Exit Function
    If mBug.IsAsking Then Exit Function
    r = mBug.Value(Expression, mFrame, True)
    If r = "" Or Left$(r, 1) = "<" Then Exit Function
    w = Split(r & vbTab, vbTab)
    ValueTip = Expression & " = " & mBug.Plain(w(1))
End Function

' The value and the type, or why it has none (Quick Watch).
Public Function ValueOf(ByVal Expression As String) As String
    Dim r As String, w() As String
    If State <> dskBreak Then Exit Function
    r = mBug.Value(Expression, mFrame)
    If Left$(r, 1) = "<" Then ValueOf = r: Exit Function
    w = Split(r & vbTab & vbTab, vbTab)
    ValueOf = mBug.Plain(w(1)) & "   (" & mBug.Plain(w(2)) & ")"
End Function

' ---------------------------------------------------------------- watches

Private Function MayWatch() As Boolean
    MayWatch = (mBug.State <> dbgRunning)
    If Not MayWatch Then MsgBox "Watches can be changed in break mode or while no program runs.", vbExclamation, IDE_NAME
End Function

Public Sub AddWatch(ByVal Expression As String, ByVal Kind As Long, ByVal ModuleName As String, ByVal ProcName As String)
    If Not MayWatch() Then Exit Sub
    mBug.AddWatch Expression, Kind, ModuleName, ProcName
    FillWatches
End Sub

Public Sub RemoveWatch(ByVal Key As String)
    If Left$(Key, 1) <> "w" Then Exit Sub
    If Not MayWatch() Then Exit Sub
    mBug.RemoveWatch Val(Mid$(Key, 2))
    FillWatches
End Sub

' The project was closed.
Public Sub ForgetWatches()
    Dim rows() As String, k As Long
    rows = Split(mBug.Watches(), vbLf)
    For k = 0 To UBound(rows)
        If rows(k) <> "" Then mBug.RemoveWatch Val(rows(k))
    Next
    FillWatches
End Sub

' What a watch is: expression, kind, module, procedure.
Public Function WatchAt(ByVal Key As String) As String
    Dim rows() As String, w() As String, k As Long
    rows = Split(mBug.Watches(mFrame), vbLf)
    For k = 0 To UBound(rows)
        w = Split(rows(k) & String$(8, vbTab), vbTab)
        If "w" & w(0) = Key Then WatchAt = mBug.Plain(w(4)) & vbTab & w(1) & vbTab & w(2) & vbTab & w(3): Exit Function
    Next
End Function

Public Property Get ModuleNow() As String
    If State = dskBreak Then ModuleNow = mBug.Module
End Property
