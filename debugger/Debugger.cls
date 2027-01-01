VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Debugger"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The engine of the source-level debugger (compiler/DESIGN.md "The debugger"): it starts a program made with -debug and gives an IDE
' all that VB6's break mode does. Everything happens on the caller's thread: Poll, called often (from a Timer), looks for what
' the program has said and raises the events; Wait does so until the program stops or ends.
' Modules are named as in the program; lines count from 1. Lists are texts: rows end with vbLf, their fields with vbTab.
Option Explicit

Public Event Stopped(ByVal Reason As String)     ' break, breakpoint, cursor, step, watch, error, stop, assert
Public Event Resumed()
Public Event Printed(ByVal Text As String)       ' Debug.Print
Public Event Answered(ByVal Text As String)      ' what an Execute that a breakpoint held up shows in the end
Public Event ValueCame()                         ' a value that ran on (Resumed) has come after all: the program stands where it stood
Public Event Known()                             ' a value that Watches could not give at once is there: it gives it now
Public Event Ended(ByVal ExitCode As Long)

Public Enum DebugErrorMode
    dbgUnhandledErrors = 0
    dbgInClassModule = 1
    dbgAllErrors = 2
End Enum

Public Enum DebugState
    dbgNotRunning = 0
    dbgRunning = 1
    dbgBreak = 2
End Enum

Public Enum DebugWatchKind
    dbgWatchValue = 0
    dbgBreakWhenTrue = 1
    dbgBreakWhenChanged = 2
End Enum

' A module of the program that is made with -debug: the program itself, a DLL or control in it, or an ActiveX EXE that it has started.
Private Type Part
    Process As Long
    Pipe As LongPtr
    Map As LongPtr                   ' memory that both see, its size and name
    Bytes As Long
    MapName As String
    Card As String                   ' where it keeps what the other parts need to know
    First As Long                    ' its modules in mMods
    Count As Long
    Bases As String                  ' PatchBases
End Type
Private Type ModuleInfo
    Name As String
    File As String
    At As Long                       ' where its lines are in the map
    Lines As String                  ' " 3 4 7 ": those one can stop at
    Slots As String                  ' after a change of the code " 3:120 4:121 ": the same, with where each is
    Part As Long
End Type
Private Type BreakLine
    File As String
    Module As String
    Line As Long
End Type
Private Type WatchInfo
    Id As Long
    Text As String
    Kind As DebugWatchKind
    Module As String
    Proc As String
End Type
' Where the program stands; an Execute that calls into the program puts one aside.
Private Type StopInfo
    Part As Long
    Reason As String
    Module As String
    Proc As String
    Line As Long
    Column As Long
    Thread As Long
    Number As Long
    Text As String
    Frame As String
End Type

' A value that needs code of the program: Watches waits for it with Known, and until the program goes on it is not worked out again.
Private Type ValueInfo
    What As String                   ' the command for it
    Reply As String                  ' "": it is not known yet
End Type
Private Const VALUE_LIMIT As Long = 3000     ' milliseconds: a value in Watches that takes longer is broken off; the caller does not wait for it
Private Const WAIT_LIMIT As Long = 1000      ' the same where the caller waits
Private Const LEAVE_LIMIT As Long = 500      ' so long what is broken off may need to come to an end

Private mState As DebugState
Private mName As String
Private mListener As LongPtr
Private mProcess As LongPtr
Private mProcessId As Long
Private mStartInto As Boolean
Private mParts() As Part
Private mPartCount As Long
Private mMods() As ModuleInfo
Private mModCount As Long
Private mBreaks() As BreakLine
Private mBreakCount As Long
Private mWatches() As WatchInfo
Private mWatchCount As Long
Private mLastWatch As Long
Private mErrors As DebugErrorMode
Private mNow As StopInfo
Private mOuter() As StopInfo         ' the stops whose Execute is not finished
Private mOuterCount As Long
Private mExitCode As Long
Private mIsInto As Boolean           ' the last command was StepInto
Private mTheirs As String            ' Components

Private mLater() As String           ' stops of other processes while one is looked at: the part's number, a space, the message
Private mLaterCount As Long
Private mReply As String
Private mHasReply As Boolean
Private mAsks As Boolean             ' a question is on its way, whose answer may need code of the program:
Private mAskPart As Long             ' where,
Private mAsked As Double             ' since when,
Private mGaveUp As Boolean           ' and that it is to be broken off
Private mOwes As Boolean             ' it was not: the program counts as running until the answer comes,
Private mOwed As String              ' which is this command's
Private mLimit As Long               ' and had this limit
Private mInside As Boolean           ' somebody waits for an answer now: Poll begins nothing
Private mValues() As ValueInfo
Private mValueCount As Long
Private mTurn As Long                ' the one of them that is worked out now, or -1

Private Sub Class_Initialize()
    Randomize
    ReDim mParts(0 To 7)
    ReDim mMods(0 To 31)
    ReDim mBreaks(0 To 31)
    ReDim mWatches(0 To 15)
    ReDim mOuter(0 To 7)
    ReDim mLater(0 To 7)
    ReDim mValues(0 To 7)
    mTurn = -1
End Sub

Private Sub Class_Terminate()
    If mState <> dbgNotRunning Then PortKill mProcess
    CloseAll
End Sub

' ---------------------------------------------------------------- the program

' Before Start: the components of the program that lie elsewhere for now. Each line: the name of the file that programs know, a tab, the file.
Public Property Let Components(ByVal Rows As String)
    mTheirs = Rows
End Property

' Starts the program File. StepInto: it stops at its first line. False: it cannot be started.
Public Function Start(ByVal File As String, Optional ByVal Arguments As String, Optional ByVal Folder As String, Optional ByVal StepInto As Boolean) As Boolean
    If mState <> dbgNotRunning Then Err.Raise 5, "Debugger", "a program is being debugged already"
    CloseAll
    mStartInto = StepInto

    mName = PortName()
    mListener = PortListen(mName)
    If mListener = 0 Then Err.Raise 75, "Debugger", "the debugger cannot make its pipe"
    PortSetting "UBE_PARTS", mTheirs
    mProcess = PortStart(File, Arguments, Folder, mName, mProcessId)
    PortSetting "UBE_PARTS", ""
    If mProcess = 0 Then CloseAll: Exit Function
    mState = dbgRunning
    Start = True
End Function

Private Sub CloseAll()
    Dim k As Long
    For k = 0 To mPartCount - 1
        PortClose mParts(k).Pipe
        PortForget mParts(k).Map, mParts(k).Bytes, mParts(k).MapName
        mParts(k).Map = 0
    Next
    PortClose mListener
    mListener = 0
    mPartCount = 0
    mModCount = 0
    mOuterCount = 0
    mLaterCount = 0
    mAsks = False: mOwes = False: mInside = False
    ForgetValues
    PortDone mName
    mName = ""
End Sub

' Looks once for what has happened, and raises the events. True: something had.
Public Function Poll() As Boolean
    Dim k As Long, p As LongPtr, text As String, code As Long
    If mState = dbgNotRunning Then Exit Function
    p = PortAccept(mListener, mName)
    If p <> 0 Then Welcome p: Poll = True
    If mState = dbgBreak And Not mInside Then If WorkOut() Then Poll = True
    If mState = dbgRunning And mLaterCount > 0 Then TakeLater: Poll = True: If mState <> dbgRunning Then Exit Function
    If mPartCount > 1 Then
        If HearAll() Then Poll = True
        If mState = dbgNotRunning Then Exit Function
        k = mPartCount
    End If
    For k = k To mPartCount - 1
        Do While mParts(k).Pipe <> 0
            Select Case PortWaiting(mParts(k).Pipe)
            Case -1
                PortClose mParts(k).Pipe
                mParts(k).Pipe = 0
                If mState = dbgBreak And mNow.Part = k Then mState = dbgRunning
            Case 0: Exit Do
            Case Else
                If PortReceive(mParts(k).Pipe, text) Then Hear k, text: Poll = True
                If mState = dbgNotRunning Then Exit Function
            End Select
        Loop
    Next
    If Not Poll Then
        If PortEnded(mProcess, code) Then
            mState = dbgNotRunning
            mExitCode = code
            CloseAll
            Poll = True
            RaiseEvent Ended(code)
        End If
    End If
End Function

' Of a program with several parts, each with its own pipe: all that they have said. What they print is shown in the order of its time, and before
' the rest: what the program printed before it stopped comes before that stop.
Private Function HearAll() As Boolean
    Dim k As Long, j As Long, n As Long, more As Boolean, text As String, w() As String, said() As String, from() As Long, count As Long
    Dim shown() As String, at() As Double, prints As Long, t As Double
    ReDim said(0 To 15): ReDim from(0 To 15): ReDim shown(0 To 15): ReDim at(0 To 15)
    Do
        more = False
        For k = 0 To mPartCount - 1
            If mParts(k).Pipe <> 0 Then
                Select Case PortWaiting(mParts(k).Pipe)
                Case -1
                    PortClose mParts(k).Pipe
                    mParts(k).Pipe = 0
                    If mState = dbgBreak And mNow.Part = k Then mState = dbgRunning
                Case 0
                Case Else
                    If PortReceive(mParts(k).Pipe, text) Then
                        more = True
                        n = n + 1
                        If Left$(text, 6) = "print" & vbTab Then
                            w = Split(text & vbTab, vbTab)
                            t = Val(w(2))
                            If prints > UBound(at) Then ReDim Preserve at(0 To 2 * prints): ReDim Preserve shown(0 To 2 * prints)
                            For j = prints To 1 Step -1
                                If at(j - 1) <= t Then Exit For
                                at(j) = at(j - 1): shown(j) = shown(j - 1)
                            Next
                            at(j) = t: shown(j) = w(1)
                            prints = prints + 1
                        Else
                            If count > UBound(from) Then ReDim Preserve from(0 To 2 * count): ReDim Preserve said(0 To 2 * count)
                            from(count) = k: said(count) = text
                            count = count + 1
                        End If
                    End If
                End Select
            End If
        Next
    Loop While more And n < 300              ' (one that prints without end must not hold up the rest)
    HearAll = (n > 0)
    For k = 0 To prints - 1
        RaiseEvent Printed(Plain(shown(k)))
    Next
    For k = 0 To count - 1
        If mState = dbgNotRunning Then Exit Function
        Hear from(k), said(k)
    Next
End Function

' Until the program stops or has ended, but at most Milliseconds. False: it is still running.
Public Function Wait(ByVal Milliseconds As Long) As Boolean
    Dim begun As Double, passed As Double
    begun = Timer
    Do While mState = dbgRunning
        If Not Poll() Then
            passed = Timer - begun
            If passed < 0 Then passed = passed + 86400          ' (midnight)
            If passed * 1000 >= Milliseconds Then Exit Function
            PortSleep 1
        End If
    Loop
    Wait = True
End Function

' A part of the program has connected: its modules, and what it needs to know from the start.
Private Sub Welcome(ByVal Pipe As LongPtr)
    Dim text As String, lines() As String, w() As String, k As Long, p As Long, name As String, bytes As Long, id As Long
    id = PortClient(Pipe)
    If Not PortReceive(Pipe, text) Then PortClose Pipe: Exit Sub
    lines = Split(text, vbLf)
    w = Split(lines(0), vbTab)
    If w(0) <> "hello" Then PortClose Pipe: Exit Sub
    If id <> mProcessId And w(4) <> "server" Then PortClose Pipe: Exit Sub          ' (a program that it has started itself)
    bytes = CLng(w(2))
    p = mPartCount
    If p > UBound(mParts) Then ReDim Preserve mParts(0 To 2 * p)
    mPartCount = p + 1
    mParts(p).Pipe = Pipe
    mParts(p).Process = id
    mParts(p).Map = PortMemory(bytes, name)
    mParts(p).Bytes = bytes
    mParts(p).MapName = name
    mParts(p).Card = w(3)
    mParts(p).Bases = ""
    mParts(p).First = mModCount
    mParts(p).Count = UBound(lines)
    For k = 1 To UBound(lines)
        w = Split(lines(k), vbTab)
        If mModCount > UBound(mMods) Then ReDim Preserve mMods(0 To 2 * mModCount)
        With mMods(mModCount)
            .Name = Plain(w(0))
            .File = Plain(w(1))
            .At = CLng(w(2))
            .Lines = w(4) & " "
            .Slots = ""
            .Part = p
        End With
        mModCount = mModCount + 1
    Next
    If mParts(p).Map = 0 Then PortSend Pipe, "no": Exit Sub
    PortSetByte mParts(p).Map + 2, mErrors
    For k = 0 To mBreakCount - 1
        MarkLine mBreaks(k).Module, mBreaks(k).Line, 1, True, p, mBreaks(k).File
    Next
    ' (a step that leads into it, before it could be told)
    If mIsInto And mState = dbgRunning Then WishStep p, "0"
    PortSend Pipe, "map" & vbTab & name & vbTab & IIf(mStartInto, "into", "") & vbTab & Field(WatchText())
    mStartInto = False
End Sub

' What part K says.
Private Sub Hear(ByVal K As Long, ByVal Text As String)
    Dim w() As String
    w = Split(Text & vbTab, vbTab)
    Select Case w(0)
    Case "print"
        RaiseEvent Printed(Plain(w(1)))
    Case "stop"
        If mState = dbgBreak And mNow.Line <> -1 Then
            If mLaterCount > UBound(mLater) Then ReDim Preserve mLater(0 To 2 * mLaterCount)
            mLater(mLaterCount) = K & " " & Text
            mLaterCount = mLaterCount + 1
            Exit Sub
        End If
        mIsInto = False
        ForgetValues
        w = Split(Text, vbTab)
        With mNow
            .Part = K
            .Reason = w(1)
            .Module = w(2)
            .Proc = w(3)
            .Line = CLng(w(4))
            .Thread = CLng(w(5))
            .Number = CLng(w(6))
            .Text = Plain(w(7))
            .Frame = w(8)
            .Column = CLng(w(9))
        End With
        mState = dbgBreak
        ClearWishes
        HoldOthers
        RaiseEvent Stopped(mNow.Reason)
    Case "run"
        ' (when a step has led into another part, that part's stop may have been heard first)
        If K = mNow.Part Then
            mState = dbgRunning
            RaiseEvent Resumed
        End If
    Case Else
        ' the answer to a command
        If mOwes Then
            mOwes = False
            BackToBreak
            If Left$(Text, 9) = "error" & vbTab & "18" & vbTab Then Text = Broken(mLimit)
            Learn mOwed, Text
            RaiseEvent ValueCame
        ElseIf (w(0) = "shown" Or w(0) = "error") And mOuterCount > 0 And mState = dbgRunning Then
            mOuterCount = mOuterCount - 1
            mNow = mOuter(mOuterCount)
            mState = dbgBreak
            HoldOthers
            RaiseEvent Answered(ShownText(Text))
        Else
            mReply = Text
            mHasReply = True
        End If
    End Select
End Sub

' The program goes on, and another process stopped in the meantime: it is its turn. (Not when only the command that is done now asked for it.)
Private Sub TakeLater()
    Dim text As String, k As Long, part As Long, reason As String
    text = mLater(0)
    For k = 1 To mLaterCount - 1
        mLater(k - 1) = mLater(k)
    Next
    mLaterCount = mLaterCount - 1
    part = Val(text)
    text = Mid$(text, InStr(text, " ") + 1)
    reason = Split(text, vbTab)(1)
    If mParts(part).Pipe = 0 Then Exit Sub
    If reason = "step" Or reason = "break" Then PortSend mParts(part).Pipe, "go" Else Hear part, text
End Sub

Private Function IsNear(ByVal K As Long) As Boolean
    IsNear = (mParts(K).Process = mParts(mNow.Part).Process)
End Function

' It has stopped in one part: the threads in the others wait, and that part learns where to find them all. (Other processes run on, as in VB6.)
Private Sub HoldOthers()
    Dim k As Long, a As LongPtr, cards As String
    For k = 0 To mPartCount - 1
        If mParts(k).Pipe <> 0 And IsNear(k) Then
            cards = cards & " " & mParts(k).Card
            If k <> mNow.Part Then
                a = mParts(k).Map
                PortSetByte a + 3, 1
                PortSetLong a + 4, mNow.Thread
                PortSetByte a + 1, 4
            End If
        ElseIf mParts(k).Pipe <> 0 Then
            PortSetByte mParts(k).Map + 3, 1           ' (a step that began there is over)
        End If
    Next
    If mPartCount > 1 Then PortSend mParts(mNow.Part).Pipe, "parts" & vbTab & Mid$(cards, 2)
End Sub

' Part K shall stop at its next statement in a frame older than Frame: on the thread that goes on now, or in another process on any.
Private Sub WishStep(ByVal K As Long, ByVal Frame As String)
    Dim a As LongPtr
    a = mParts(K).Map
    PortSetLong a + 4, IIf(IsNear(K), mNow.Thread, 0)
    PortSetLongLong a + 8, IIf(IsNear(K), Frame, "0")
    PortSetByte a + 1, 2
End Sub

' It goes on: the others too. How: "", or how a step may end in one of them.
Private Sub FreeOthers(ByVal How As String)
    Dim k As Long, yes As Boolean, far As Boolean, r() As String, w() As String, mine As String
    If mPartCount < 2 Then Exit Sub
    If How = "into" Then yes = True: far = True
    If How = "over" Or How = "out" Then
        ' only when the procedure was called from another part
        r = Split(Rows(Ask("stack" & vbTab & "0" & vbTab & "1")), vbLf)
        If UBound(r) > 1 Then
            w = Split(r(0), vbTab): mine = w(4)
            w = Split(r(1), vbTab): yes = (w(4) <> mine)
        Else
            far = (mParts(mNow.Part).Process <> mProcessId)              ' (the program that started it may have called it)
        End If
    End If
    For k = 0 To mPartCount - 1
        If k <> mNow.Part And mParts(k).Pipe <> 0 Then
            If IIf(IsNear(k), yes, far) Then WishStep k, IIf(How = "into", "0", mNow.Frame) Else PortSetByte mParts(k).Map + 1, 0
        End If
    Next
End Sub

' It has stopped: Run To Cursor and wishes to break are over.
Private Sub ClearWishes()
    Dim k As Long, j As Long, n As Long, a As LongPtr, w() As String
    For k = 0 To mPartCount - 1
        If mParts(k).Pipe <> 0 Then PortSetByte mParts(k).Map + 1, 0
    Next
    For k = 0 To mModCount - 1
        If mParts(mMods(k).Part).Pipe <> 0 Then
            w = Split(Trim$(IIf(mMods(k).Slots <> "", mMods(k).Slots, mMods(k).Lines)), " ")
            For j = 0 To UBound(w)
                a = mParts(mMods(k).Part).Map
                If InStr(w(j), ":") > 0 Then a = a + CLng(Mid$(w(j), InStr(w(j), ":") + 1)) Else a = a + mMods(k).At + CLng(w(j))
                n = PortByte(a)
                If (n And 2) <> 0 Then PortSetByte a, n And 1
            Next
        End If
    Next
End Sub

Public Property Get State() As DebugState
    State = mState
End Property

Public Property Get ExitCode() As Long
    ExitCode = mExitCode
End Property

' Where it stands, and why (in break mode).
Public Property Get Reason() As String
    Reason = mNow.Reason
End Property

Public Property Get Module() As String
    Module = mNow.Module
End Property

' The file of that module, as the compiler had it: a program and its DLLs may have modules of the same name.
Public Property Get SourceFile() As String
    SourceFile = FileIn(mNow.Part, mNow.Module)
End Property

Private Function FileIn(ByVal Part As Long, ByVal Module As String) As String
    Dim k As Long
    For k = 0 To mModCount - 1
        If mMods(k).Part = Part And LCase$(mMods(k).Name) = LCase$(Module) Then FileIn = mMods(k).File: Exit Function
    Next
End Function

Public Property Get Procedure() As String
    Procedure = mNow.Proc
End Property

Public Property Get Line() As Long
    Line = mNow.Line
End Property

' Where in the line the statement begins when it is not the line's first (a = 1: b = 2); 0: it is the first.
Public Property Get Column() As Long
    Column = mNow.Column
End Property

Public Property Get Thread() As Long
    Thread = mNow.Thread
End Property

Public Property Get ErrorNumber() As Long
    ErrorNumber = mNow.Number
End Property

' The description of the error, or the number of the watch.
Public Property Get ErrorText() As String
    ErrorText = mNow.Text
End Property

' The modules it knows: name, file.
Public Property Get Modules() As String
    Dim k As Long
    For k = 0 To mModCount - 1
        Modules = Modules & mMods(k).Name & vbTab & mMods(k).File & vbLf
    Next
End Property

' ---------------------------------------------------------------- going on

Private Sub NeedBreak()
    If mState <> dbgBreak Then Err.Raise 5, "Debugger", "the program is not in break mode"
End Sub

Private Sub GoOn(ByVal What As String)
    NeedBreak
    StopAsking
    If mState <> dbgBreak Then Exit Sub
    ForgetValues
    FreeOthers What
    mIsInto = (What = "into")
    mState = dbgRunning
    PortSend mParts(mNow.Part).Pipe, What
End Sub

Public Sub Continue()
    GoOn "go"
End Sub

Public Sub StepInto()
    GoOn "into"
End Sub

Public Sub StepOver()
    GoOn "over"
End Sub

Public Sub StepOut()
    GoOn "out"
End Sub

' After an error: the program gets it (its handler, or the end), instead of trying the statement again.
Public Sub PassError()
    GoOn "pass"
End Sub

' Run To Cursor. False: that line is no statement.
Public Function RunTo(ByVal Module As String, ByVal Line As Long, Optional ByVal SourceFile As String) As Boolean
    NeedBreak
    If Not MarkLine(Module, Line, 2, True, -1, SourceFile) Then Exit Function
    GoOn "go"
    RunTo = True
End Function

' Set Next Statement, to the first statement of the line or the one at Column: "" when it is done, else why it cannot be.
Public Function SetNext(ByVal Line As Long, Optional ByVal Column As Long) As String
    Dim r As String
    NeedBreak
    r = Ask("next" & vbTab & Line & vbTab & Column)
    If Left$(r, 3) = "ok" & vbTab Then mNow.Line = Line: mNow.Column = Column Else SetNext = Mid$(r, 4)
End Function

' Break (Ctrl+Break): it stops at the next statement of any thread.
Public Sub Break()
    Dim k As Long
    For k = 0 To mPartCount - 1
        If mParts(k).Pipe <> 0 Then PortSetByte mParts(k).Map + 1, 1
    Next
End Sub

' End: in break mode as the statement End, else the process is ended.
Public Sub EndProgram()
    If mState = dbgNotRunning Then Exit Sub
    If mState = dbgBreak Then
        StopAsking
        If mParts(mNow.Part).Process <> mProcessId Or mState <> dbgBreak Then PortKill mProcess
        If mState = dbgBreak Then GoOn "end"
    Else
        PortKill mProcess
    End If
End Sub

' ---------------------------------------------------------------- changed code (compiler/DESIGN.md "Changing code in break mode")

' Which part of the program has the module of the file SourceFile, in the process that has stopped; "": the part that has stopped. -1: none has it (now).
Private Function PartOf(ByVal SourceFile As String) As Long
    Dim k As Long
    PartOf = mNow.Part
    If SourceFile = "" Then Exit Function
    For k = 0 To mModCount - 1
        If mParts(mMods(k).Part).Pipe <> 0 And IsNear(mMods(k).Part) Then If SameFile(mMods(k).File, SourceFile) Then PartOf = mMods(k).Part: Exit Function
    Next
    PartOf = -1
End Function

Private Function SameFile(ByVal A As String, ByVal B As String) As Boolean
#If Win32 Then
    SameFile = (LCase$(Replace(A, "/", "\")) = LCase$(Replace(B, "/", "\")))
#Else
    SameFile = (A = B)
#End If
End Function

' The question to a part: the one that has stopped passes it on.
Private Function AskPart(ByVal Part As Long, ByVal What As String) As String
    If Part <> mNow.Part Then What = "at" & vbTab & mParts(Part).Card & vbTab & What
    AskPart = Ask(What)
End Function

' For the compiler's -patch: where the program lies, and each library that ApplyPatch gave it. "": it is not made with -edit. A DLL or control that the
' program uses is changed by itself: SourceFile is the file of one of its modules, as the compiler had it. "": also when the program has not loaded it.
Public Function PatchBases(Optional ByVal SourceFile As String) As String
    Dim r As String, p As Long
    NeedBreak
    p = PartOf(SourceFile)
    If p < 0 Then Exit Function
    If mParts(p).Bases = "" Then
        r = AskPart(p, "base")
        If Left$(r, 3) = "ok" & vbTab Then mParts(p).Bases = Mid$(r, 4)
    End If
    PatchBases = mParts(p).Bases
End Function

' The program takes the library File, which the compiler made with -patch: "" when it is done, else why it cannot be. Breakpoints stay on the lines with
' their numbers: whoever knows how the lines moved sets them anew. SourceFile: as PatchBases.
Public Function ApplyPatch(ByVal File As String, Optional ByVal SourceFile As String) As String
    Dim r As String, rows() As String, w() As String, k As Long, j As Long, name As String, p As Long
    NeedBreak
    If PatchBases(SourceFile) = "" Then ApplyPatch = "the program is not made for changes": Exit Function
    p = PartOf(SourceFile)
    ForgetValues
    r = AskPart(p, "patch" & vbTab & Field(File))
    If Left$(r, 3) <> "ok" & vbTab Then ApplyPatch = Plain(Mid$(r, 4)): Exit Function
    rows = Split(r, vbLf)
    w = Split(rows(0), vbTab)
    mParts(p).Bases = mParts(p).Bases & "," & w(1)
    If p = mNow.Part Then mNow.Line = CLng(w(2)): mNow.Column = CLng(w(3))
    ' the lines of the changed modules are elsewhere in the map: the breakpoints move there
    For k = 1 To UBound(rows)
        w = Split(rows(k), vbTab)
        name = Plain(w(0))
        For j = 0 To mBreakCount - 1
            If LCase$(mBreaks(j).Module) = LCase$(name) Then MarkLine name, mBreaks(j).Line, 1, False, p, mBreaks(j).File
        Next
        For j = 0 To mModCount - 1
            If mMods(j).Part = p And mMods(j).Name = name Then mMods(j).Slots = " " & w(1) & " "
        Next
        For j = 0 To mBreakCount - 1
            If LCase$(mBreaks(j).Module) = LCase$(name) Then MarkLine name, mBreaks(j).Line, 1, True, p, mBreaks(j).File
        Next
    Next
End Function

' ---------------------------------------------------------------- breakpoints, errors, watches

' Module k is the one called Module, of the file File ("": any), in a part that is still there.
Private Function IsThere(ByVal K As Long, ByVal Module As String, ByVal File As String) As Boolean
    If LCase$(mMods(K).Name) <> LCase$(Module) Then Exit Function
    If mParts(mMods(K).Part).Pipe = 0 Then Exit Function
    If File = "" Then IsThere = True Else IsThere = SameFile(mMods(K).File, File)
End Function

' Sets or clears the bit Bit of a line, in part Part or (-1) in all that have the module. False: no part has a statement there.
Private Function MarkLine(ByVal Module As String, ByVal Line As Long, ByVal Bit As Long, ByVal IsOn As Boolean, ByVal Part As Long, ByVal File As String) As Boolean
    Dim k As Long, map As LongPtr, p As Long, mark As String
    For k = 0 To mModCount - 1
        If (Part < 0 Or Part = mMods(k).Part) And IsThere(k, Module, File) Then
            map = mParts(mMods(k).Part).Map
            If mMods(k).Slots <> "" Then
                ' (a line may have several places: two procedures on it, of which one was changed)
                mark = " " & Line & ":"
                p = InStr(mMods(k).Slots, mark)
                Do While p > 0
                    MarkByte map + CLng(Mid$(mMods(k).Slots, p + Len(mark), InStr(p + 1, mMods(k).Slots, " ") - p - Len(mark))), Bit, IsOn
                    MarkLine = True
                    p = InStr(p + 1, mMods(k).Slots, mark)
                Loop
            ElseIf InStr(mMods(k).Lines, " " & Line & " ") > 0 Then
                MarkByte map + mMods(k).At + Line, Bit, IsOn
                MarkLine = True
            End If
        End If
    Next
End Function

Private Sub MarkByte(ByVal Address As LongPtr, ByVal Bit As Long, ByVal IsOn As Boolean)
    Dim n As Long
    n = PortByte(Address)
    If IsOn Then n = n Or Bit Else n = n And Not Bit
    PortSetByte Address, n
End Sub

' Sets or clears a breakpoint, also while the program runs or before it is started. False: the program is there, and has no
' statement on that line. SourceFile: only in the module of that file, as the compiler had it; a DLL that has it may be loaded later.
Public Function SetBreakpoint(ByVal Module As String, ByVal Line As Long, Optional ByVal IsOn As Boolean = True, Optional ByVal SourceFile As String) As Boolean
    Dim k As Long, j As Long
    SetBreakpoint = True
    If mPartCount > 0 Then
        SetBreakpoint = MarkLine(Module, Line, 1, IsOn, -1, SourceFile)
        If Not SetBreakpoint And SourceFile <> "" Then
            For k = 0 To mModCount - 1
                If IsThere(k, Module, SourceFile) Then Exit For
            Next
            SetBreakpoint = (k = mModCount)
        End If
    End If
    For k = 0 To mBreakCount - 1
        If LCase$(mBreaks(k).Module) = LCase$(Module) And mBreaks(k).Line = Line And mBreaks(k).File = SourceFile Then Exit For
    Next
    If IsOn Then
        If k < mBreakCount Or Not SetBreakpoint Then Exit Function
        If mBreakCount > UBound(mBreaks) Then ReDim Preserve mBreaks(0 To 2 * mBreakCount)
        mBreaks(mBreakCount).File = SourceFile
        mBreaks(mBreakCount).Module = Module
        mBreaks(mBreakCount).Line = Line
        mBreakCount = mBreakCount + 1
    ElseIf k < mBreakCount Then
        For j = k To mBreakCount - 2
            mBreaks(j) = mBreaks(j + 1)
        Next
        mBreakCount = mBreakCount - 1
    End If
End Function

Public Sub ClearBreakpoints()
    Do While mBreakCount > 0
        SetBreakpoint mBreaks(0).Module, mBreaks(0).Line, False, mBreaks(0).File
    Loop
End Sub

' Which errors stop the program (VB6: Tools, Options, General, Error Trapping).
Public Property Get ErrorTrapping() As DebugErrorMode
    ErrorTrapping = mErrors
End Property

Public Property Let ErrorTrapping(ByVal Mode As DebugErrorMode)
    Dim k As Long
    mErrors = Mode
    For k = 0 To mPartCount - 1
        If mParts(k).Pipe <> 0 Then PortSetByte mParts(k).Map + 2, Mode
    Next
End Property

' A watch: its number. Module and Procedure "*": wherever the program is. Set in break mode or before the start.
Public Function AddWatch(ByVal Expression As String, Optional ByVal Kind As DebugWatchKind, Optional ByVal Module As String = "*", _
    Optional ByVal Procedure As String = "*") As Long
    If mState = dbgRunning Then NeedBreak
    If mWatchCount > UBound(mWatches) Then ReDim Preserve mWatches(0 To 2 * mWatchCount)
    mLastWatch = mLastWatch + 1
    AddWatch = mLastWatch
    With mWatches(mWatchCount)
        .Id = mLastWatch
        .Text = Expression
        .Kind = Kind
        .Module = Module
        .Proc = Procedure
    End With
    mWatchCount = mWatchCount + 1
    TellWatches
End Function

Public Sub RemoveWatch(ByVal Id As Long)
    Dim k As Long, j As Long
    If mState = dbgRunning Then NeedBreak
    For k = 0 To mWatchCount - 1
        If mWatches(k).Id = Id Then
            For j = k To mWatchCount - 2
                mWatches(j) = mWatches(j + 1)
            Next
            mWatchCount = mWatchCount - 1
            Exit For
        End If
    Next
    TellWatches
End Sub

' The rows of the Watches window: number, kind, module, procedure, expression, value, type, 1 when it can be opened. A value that needs code of the program
' (a Function, a Property) is "..." at first: Known says when this gives it.
Public Function Watches(Optional ByVal Frame As Long) As String
    Dim k As Long, r As String, w() As String, ok As Boolean
    For k = 0 To mWatchCount - 1
        With mWatches(k)
            Watches = Watches & .Id & vbTab & .Kind & vbTab & .Module & vbTab & .Proc & vbTab & .Text & vbTab
            ok = False
            If mState = dbgBreak Then
                ok = (.Module = "*" Or LCase$(.Module) = LCase$(mNow.Module)) And (.Proc = "*" Or LCase$(.Proc) = LCase$(mNow.Proc))
            End If
            If ok Then
                r = RowIn(ValueNow("value" & vbTab & Frame & vbTab & Field(.Text)))
                If r = "" Then r = .Text & vbTab & "..." & vbTab & vbTab & "0"
                w = Split(r & vbTab & vbTab & vbTab, vbTab)
                If Left$(r, 1) = "<" Then Watches = Watches & r & vbTab & vbTab & "0" & vbLf Else Watches = Watches & w(1) & vbTab & w(2) & vbTab & w(3) & vbLf
            Else
                Watches = Watches & "<Out of context>" & vbTab & "Empty" & vbTab & "0" & vbLf
            End If
        End With
    Next
End Function

' Those that may stop the program, as it wants them.
Private Function WatchText() As String
    Dim k As Long
    For k = 0 To mWatchCount - 1
        With mWatches(k)
            If .Kind <> dbgWatchValue Then
                If WatchText <> "" Then WatchText = WatchText & vbLf
                WatchText = WatchText & .Id & vbTab & .Kind & vbTab & .Module & vbTab & .Proc & vbTab & .Text
            End If
        End With
    Next
End Function

Private Sub TellWatches()
    If mState = dbgBreak Then Ask "watch" & vbTab & Field(WatchText())
End Sub

' ---------------------------------------------------------------- what the windows show

' The answer to a command, "" when there is none: the program has gone, or counts as running. Limit: milliseconds after which what it does for that is
' broken off; 0 for a command that runs nothing of the program.
Private Function Ask(ByVal What As String, Optional ByVal Limit As Long) As String
    Dim r As Long
    If mOwes Then Exit Function
    NeedBreak
    StopAsking
    If mState <> dbgBreak Then Exit Function
    If Not Send(What) Then Exit Function
    mInside = True
    Do
        r = Heard(Limit)
        If r <> 0 Then Exit Do
        If Not Poll() Then PortSleep 1
    Loop
    mInside = False
    If r > 0 Then Ask = mReply
End Function

Private Function Send(ByVal What As String) As Boolean
    mHasReply = False
    mAsks = True
    mAskPart = mNow.Part
    mGaveUp = False
    mOwed = What
    mAsked = Timer
    Wish 0, 32
    Send = PortSend(mParts(mAskPart).Pipe, What)
    If Not Send Then mAsks = False
End Function

' The answer to what was sent: 1 it is in mReply, 0 it has not come yet, -1 none will come.
Private Function Heard(ByVal Limit As Long) As Long
    Dim passed As Double
    If mHasReply Then
        mAsks = False
        Wish 0, 4
        If mGaveUp And Limit > 0 Then mReply = Broken(Limit)
        Heard = 1
        Exit Function
    End If
    If mState <> dbgBreak Then mAsks = False: Heard = -1: Exit Function
    If mParts(mAskPart).Pipe = 0 Then mAsks = False: Heard = -1: Exit Function
    If Limit = 0 Then Exit Function
    passed = (Timer - mAsked) * 1000
    If passed < 0 Then passed = passed + 86400000          ' (midnight)
    If passed < Limit Then Exit Function
    If Not mGaveUp Then mGaveUp = True: Wish 16, 16
    If passed < Limit + LEAVE_LIMIT Then Exit Function
    ' it is where no statement comes, in a message box for example: the program runs, until that is over or End
    mAsks = False
    Heard = -1
    If mOuterCount > UBound(mOuter) Then ReDim Preserve mOuter(0 To 2 * mOuterCount)
    mOuter(mOuterCount) = mNow
    mOuterCount = mOuterCount + 1
    mNow.Line = -1
    mOwes = True
    mLimit = Limit
    mTurn = -1
    mState = dbgRunning
    RaiseEvent Resumed
End Function

Private Function Broken(ByVal Limit As Long) As String
    Broken = "error" & vbTab & "18" & vbTab & "took longer than " & Limit \ 1000 & IIf(Limit = 1000, " second", " seconds") & " and was broken off"
End Function

' While a question is worked out: Own is the wish (std-lib's DebugTalk) for the part that is asked, Near for the others of its process. What calls into
' other processes: nothing stops there meanwhile (8).
Private Sub Wish(ByVal Own As Long, ByVal Near As Long)
    Dim k As Long
    For k = 0 To mPartCount - 1
        If mParts(k).Pipe <> 0 Then
            If k = mNow.Part Then
                PortSetByte mParts(k).Map + 1, Own
            ElseIf IsNear(k) Then
                PortSetByte mParts(k).Map + 1, Near
            Else
                PortSetByte mParts(k).Map + 1, IIf(Near = 4, 0, 8)
            End If
        End If
    Next
End Sub

' It stands again where it stood before an Execute or a question that took its time.
Private Sub BackToBreak()
    mOuterCount = mOuterCount - 1
    mNow = mOuter(mOuterCount)
    mState = dbgBreak
    Wish 0, 4
    HoldOthers
End Sub

' ---- values that need code

Private Sub ForgetValues()
    mValueCount = 0
    mTurn = -1
End Sub

Private Function IndexOf(ByVal What As String) As Long
    For IndexOf = 0 To mValueCount - 1
        If mValues(IndexOf).What = What Then Exit Function
    Next
    IndexOf = -1
End Function

Private Sub Learn(ByVal What As String, ByVal Reply As String)
    Dim k As Long
    k = IndexOf(What)
    If k < 0 Then
        k = mValueCount
        If k > UBound(mValues) Then ReDim Preserve mValues(0 To 2 * k)
        mValueCount = k + 1
        mValues(k).What = What
    End If
    mValues(k).Reply = Reply
End Sub

' What the program can say without running code, or said before. "": it will be worked out (WorkOut).
Private Function ValueNow(ByVal What As String) As String
    Dim k As Long
    k = IndexOf(What)
    If k >= 0 Then ValueNow = mValues(k).Reply: Exit Function
    ValueNow = Ask(What & vbTab & "free", WAIT_LIMIT)
    If NeedsCode(ValueNow) Then ValueNow = "": Learn What, ""
End Function

Private Function NeedsCode(ByVal Reply As String) As Boolean
    NeedsCode = (Left$(Reply, 11) = "error" & vbTab & "1001" & vbTab)
End Function

' The same for a caller that waits.
Private Function ValueSoon(ByVal What As String) As String
    Dim k As Long
    ValueSoon = ValueNow(What)
    If ValueSoon <> "" Or mState <> dbgBreak Then Exit Function
    ValueSoon = Ask(What, WAIT_LIMIT)
    If ValueSoon <> "" Then Learn What, ValueSoon
End Function

' From Poll: works out the values that are wanted, one after another.
Private Function WorkOut() As Boolean
    Dim k As Long, r As Long
    If mTurn >= 0 Then
        r = Heard(VALUE_LIMIT)
        If r = 0 Then Exit Function
        If r > 0 Then mValues(mTurn).Reply = mReply
        mTurn = -1
        WorkOut = True
        If r > 0 Then RaiseEvent Known
        Exit Function
    End If
    For k = 0 To mValueCount - 1
        If mValues(k).Reply = "" Then
            If Send(mValues(k).What) Then mTurn = k
            Exit Function
        End If
    Next
End Function

' The value that is being worked out is left: something else is wanted now. (It is worked out again afterwards, if it still matters.)
Private Sub StopAsking()
    Dim r As Long, was As Boolean
    If mTurn < 0 Then Exit Sub
    mAsked = Timer
    mGaveUp = True
    Wish 16, 16
    was = mInside
    mInside = True
    Do
        r = Heard(1)
        If r <> 0 Then Exit Do
        If Not Poll() Then PortSleep 1
    Loop
    mInside = was
    mTurn = -1
End Sub

' The program counts as running because a value takes long: ValueCame comes.
Public Property Get IsOwing() As Boolean
    IsOwing = mOwes
End Property

' Values are being worked out: Known comes.
Public Property Get IsAsking() As Boolean
    Dim k As Long
    If mState <> dbgBreak Then Exit Property
    For k = 0 To mValueCount - 1
        If mValues(k).Reply = "" Then IsAsking = True: Exit Property
    Next
End Property

' The Call Stack, the newest first: module, procedure, line, column (0: the line's first statement). Of very many calls only the newest 1,000, a row without
' names that has the number of those left out as its column, and the newest call of each other procedure, with its number (for Frame) as a last field.
Public Property Get CallStack(Optional ByVal Thread As Long) As String
    CallStack = Rows(Ask("stack" & vbTab & Thread))
End Property

' The same, with a fifth field: the module's file, as the compiler had it. (So the number of a call is the sixth.)
Public Property Get CallFiles(Optional ByVal Thread As Long) As String
    Dim r() As String, w() As String, k As Long, j As Long
    r = Split(Rows(Ask("stack" & vbTab & Thread & vbTab & "1")), vbLf)
    For k = 0 To UBound(r)
        w = Split(r(k), vbTab)
        If UBound(w) >= 4 Then
            For j = 0 To mPartCount - 1
                If mParts(j).Pipe <> 0 And mParts(j).Card = w(4) And IsNear(j) Then Exit For
            Next
            If j < mPartCount Then w(4) = FileIn(j, w(0)) Else w(4) = ""
            CallFiles = CallFiles & Join(w, vbTab) & vbLf
        ElseIf r(k) <> "" Then
            CallFiles = CallFiles & r(k) & vbLf
        End If
    Next
End Property

' The threads that run code of the program: number, 1 for the one that stopped, module, procedure, line.
Public Property Get Threads() As String
    Threads = Rows(Ask("threads"))
End Property

' The Locals window for the procedure number Frame of the call stack: name, value, type, 1 when it can be opened, and what Members wants for that.
Public Property Get Locals(Optional ByVal Frame As Long) As String
    Locals = Rows(Ask("locals" & vbTab & Frame, WAIT_LIMIT))
End Property

' What is inside a row that can be opened: the same fields. A last row "..." with 2 says From which number it goes on (its last field). When Expression needs
' code of the program this waits for it, a second at most.
Public Property Get Members(ByVal Expression As String, Optional ByVal Frame As Long, Optional ByVal From As Long) As String
    Members = Rows(ValueSoon("open" & vbTab & Frame & vbTab & Field(Expression) & vbTab & From))
End Property

' A value as a row, or <why it has none>. OnlyLook: nothing of the program runs for it, no procedure, no Property, no default member, and no As New
' object is made (the tip at the mouse); else this waits for it, a second at most (Quick Watch).
Public Function Value(ByVal Expression As String, Optional ByVal Frame As Long, Optional ByVal OnlyLook As Boolean) As String
    Dim what As String
    what = "value" & vbTab & Frame & vbTab & Field(Expression)
    If OnlyLook Then Value = RowIn(Ask(what & vbTab & "free", WAIT_LIMIT)) Else Value = RowIn(ValueSoon(what))
End Function

Private Function RowIn(ByVal Reply As String) As String
    RowIn = Rows(Reply)
    If Right$(RowIn, 1) = vbLf Then RowIn = Left$(RowIn, Len(RowIn) - 1)
End Function

' A line of the Immediate window: what it shows. IsHeld: a breakpoint in what it calls has stopped it; the rest comes with Answered.
' Patience: when it takes more milliseconds than that, the program counts as running (IsHeld too): Break and EndProgram work, and the rest comes with
' Answered. It may never be done: a procedure in a loop, or one that waits for the lock of a thread that is held. Less than 0: waits for it.
Public Function Execute(ByVal Text As String, Optional ByVal Frame As Long, Optional IsHeld As Boolean, Optional ByVal Patience As Long = -1) As String
    NeedBreak
    StopAsking
    If mState <> dbgBreak Then IsHeld = True: Exit Function
    ForgetValues
    mInside = True
    Execute = Execute1(Text, Frame, IsHeld, Patience)
    mInside = False
End Function

Private Function Execute1(ByVal Text As String, ByVal Frame As Long, IsHeld As Boolean, ByVal Patience As Long) As String
    Dim part As Long, begun As Double, passed As Double
    part = mNow.Part
    IsHeld = False
    If mOuterCount > UBound(mOuter) Then ReDim Preserve mOuter(0 To 2 * mOuterCount)
    mOuter(mOuterCount) = mNow
    mOuterCount = mOuterCount + 1
    mHasReply = False
    mNow.Line = -1
    If Not PortSend(mParts(part).Pipe, "do" & vbTab & Frame & vbTab & Field(Text)) Then Exit Function
    Do Until mHasReply
        If Not Poll() Then PortSleep 1
        If mState = dbgNotRunning Then Exit Function
        ' (it has stopped in what it calls. What is in mReply by now is the answer to a question of whoever heard of that.)
        If mNow.Line <> -1 Then IsHeld = True: Exit Function
        If Patience >= 0 And Not mHasReply Then
            If begun = 0 Then begun = Timer
            passed = Timer - begun
            If passed < 0 Then passed = passed + 86400              ' (midnight)
            If passed * 1000 >= Patience Then mState = dbgRunning: IsHeld = True: Exit Function
        End If
    Loop
    mOuterCount = mOuterCount - 1
    mNow = mOuter(mOuterCount)
    HoldOthers
    Execute1 = ShownText(mReply)
End Function

Private Function ShownText(ByVal Reply As String) As String
    Dim w() As String
    w = Split(Reply & vbTab & vbTab & vbTab, vbTab)
    If w(0) = "shown" Then ShownText = Plain(w(1)) Else ShownText = Plain(w(3)) & "Run-time error '" & w(1) & "': " & Plain(w(2)) & vbCrLf
End Function

' The rows of an answer, or <the error>.
Private Function Rows(ByVal Reply As String) As String
    Dim w() As String
    If Reply = "" Then Exit Function
    If Left$(Reply, 6) = "error" & vbTab Then
        w = Split(Reply, vbTab)
        Rows = "<" & Plain(w(2)) & ">"
    ElseIf InStr(Reply, vbLf) > 0 Then
        Rows = Mid$(Reply, InStr(Reply, vbLf) + 1) & vbLf
    End If
End Function

' ---------------------------------------------------------------- texts in messages (as DebugTalk's)

Private Function Field(ByVal Text As String) As String
    Text = Replace(Text, "\", "\\")
    Text = Replace(Text, vbTab, "\t")
    Text = Replace(Text, vbCr, "\r")
    Field = Replace(Text, vbLf, "\n")
End Function

' A field as it was, for whoever shows it.
Public Function Plain(ByVal Text As String) As String
    Dim k As Long, c As String
    If InStr(Text, "\") = 0 Then Plain = Text: Exit Function
    k = 1
    Do While k <= Len(Text)
        c = Mid$(Text, k, 1)
        If c = "\" Then
            k = k + 1
            c = Mid$(Text, k, 1)
            If c = "t" Then c = vbTab Else If c = "n" Then c = vbLf Else If c = "r" Then c = vbCr
        End If
        Plain = Plain & c
        k = k + 1
    Loop
End Function
