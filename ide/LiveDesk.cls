VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LiveDesk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A project's own controls, and those of its libraries, for the designers (ide/DESIGN.md "Live controls"): makes the program that has them (the project
' itself with -live), starts it, and starts it again when a control has ended it. A FormBox asks here and gets the answers as events.
Option Explicit

Public Event Ready()                                               ' the program runs, and knows no control yet: ask for all
Public Event Lost()                                                ' it does not run any more
Public Event Answered(ByVal Id As Long, ByVal A As PropertyBag, ByVal Look As StdPicture)
Public Event Said(ByVal Text As String)                            ' for the status line

Private Const WAIT_LONG As Double = 10       ' seconds without an answer: the control that was asked does not come back
Private mProject As ProjectDoc
Private WithEvents mLink As LiveLink
Private mJob As MakeJob
Private mFile As String             ' the program that runs, or is being made
Private mStamp As String            ' what it was made of,
Private mLevel As Long              ' and how much of it: see TextFor
Private mTriedStamp As String       ' nothing can be made of this
Private mProblem As String          ' the compiler's first message
Private mSignOf() As String         ' by the numbers of the controls: what the control is, for the ones that fail; "": the number is free
Private mTop As Long
Private mOwes() As Long             ' the numbers of the controls whose answers are still to come, the oldest first
Private mOweCount As Long
Private mBad As Collection          ' the signs of controls that ended the program
Private mEnds As Long               ' how often it ended without anyone to blame
Private mLooks As Collection        ' the last pictures, by sign and size
Private mLookKeys As Collection
Private mPaging As Boolean          ' a dialog of property pages is open: the user may take any time
Private mGotId As Long              ' AskNow: whose answer it waits for,
Private mGot As PropertyBag         ' and the answer

Private mLastWords As String               ' the error that ended the program
Private mNote As String                    ' what the status line says of the last control that ended it

Private Sub Class_Initialize()
    Set mJob = New MakeJob
    Set mBad = New Collection
    Set mLooks = New Collection: Set mLookKeys = New Collection
    ReDim mSignOf(0 To 63): ReDim mOwes(0 To 63)
End Sub

Public Property Get Project() As ProjectDoc
    Set Project = mProject
End Property

Public Property Set Project(ByVal NewProject As ProjectDoc)
    Set mProject = NewProject
End Property

Public Property Get Runs() As Boolean
    If Not mLink Is Nothing Then Runs = mLink.Runs
End Property

' Why the project's own controls are not there, "" when they are.
Public Property Get Missing() As String
    If mLevel = 2 Then Missing = mProblem
End Property

' There is something to wait for: the main window looks more often.
Public Property Get Waits() As Boolean
    Waits = mOweCount > 0 Or mJob.Runs
End Property

Public Property Get ProcessId() As Long
    If Runs Then ProcessId = mLink.ProcessId
End Property

' ---------------------------------------------------------------- making the program

' A designer shows controls that are not VB's own: the program for them is made, if the code has changed since the last one.
Public Sub Want()
    Dim s As String
    If mProject Is Nothing Then Exit Sub
    s = StampOf()
    If s = mStamp And (Runs Or mJob.Runs) Then Exit Sub
    If s = mTriedStamp Then Exit Sub
    If mJob.Runs Then mJob.Cancel
    ' (the program that runs has the old code: its controls keep their pictures until the new one is there)
    If Runs Then mLink.Finish: ForgetAll: RaiseEvent Lost
    mStamp = s: mLevel = 0
    Set mBad = New Collection: mEnds = 0: mNote = ""
    MakeIt
End Sub

Private Function FolderOf() As String
    FolderOf = JoinPath(StateFolder(), "live")
End Function

' (Several IDEs may have the same project open. Each makes files of its own, <project>-<stamp><level>-<process>, and a file gets that name when it is complete:
' so any that fits serves.)
Private Sub MakeIt()
    Dim s As String, f As String, exe As String
    f = FolderOf()
    If Not FolderExists(f) Then MakeFolder f
    exe = IIf(PathSeparator() = "\", ".exe", "")
    s = Dir$(JoinPath(f, mProject.Name & "-" & mStamp & mLevel & "-*"))
    If s <> "" Then mFile = JoinPath(f, s): StartIt: Exit Sub
    mFile = JoinPath(f, mProject.Name & "-" & mStamp & mLevel & "-" & ProcessNow() & exe)
    mJob.Purpose = "live"
    s = mJob.Begin(Work, mProject, NewFile(), PathSeparator() = "/", "-live", TextFor(mLevel))
    If s <> "" Then mTriedStamp = mStamp: RaiseEvent Said("The controls are shown as boxes: " & s) Else RaiseEvent Said("Making the controls of " & mProject.Name & " ready...")
End Sub

Private Function NewFile() As String
    NewFile = JoinPath(FolderOf(), "new-" & FilePart(mFile))
End Function

' (ProcessId is that of the program here)
Private Function ProcessNow() As Long
    ProcessNow = IdeFiles.ProcessOfIde()
End Function

' The process that has made a file of the folder.
Private Function MakerOf(ByVal File As String) As Long
    MakerOf = Val(Mid$(File, InStrRev(File, "-") + 1))
End Function

' The project's file: 0 all of it; 1 without its forms, which may be half written; 2 only the libraries.
Private Function TextFor(ByVal Level As Long) As String
    Dim w() As String, k As Long, key As String, out As String
    w = Split(Replace(mProject.FileText(), vbCrLf, vbLf), vbLf)
    For k = 0 To UBound(w)
        key = LCase$(Trim$(Left$(w(k), InStr(w(k) & "=", "=") - 1)))
        Select Case key
        Case "form", "userdocument", "iconform", "startup": If Level > 0 Then key = "-"
        Case "module", "class", "usercontrol", "propertypage", "librarycopy", "resfile32": If Level > 1 Then key = "-"
        End Select
        If key <> "-" Then out = out & w(k) & vbCrLf
    Next
    TextFor = out
End Function

' A number for all that the controls are made of: the project's file and its modules. (Forms do not count: a control hardly shows them, and they change all
' the time.)
Private Function StampOf() As String
    Dim h1 As LongLong, h2 As LongLong, d As ModuleDoc, exe As String
    h1 = 7: h2 = 11
    exe = JoinPath(App.Path, App.EXEName)
    If PathSeparator() = "\" And LCase$(Right$(exe, 4)) <> ".exe" Then exe = exe & ".exe"
    AddUp FileStamp(exe) & mProject.PlaceForCompiler & vbLf & mProject.FileText(), h1, h2
    For Each d In mProject.Docs
        If d.Kind <> "form" And d.Kind <> "userdocument" Then
            If d.Dirty Then AddUp d.Name & vbLf & d.FileText(), h1, h2 Else AddUp d.Name & vbLf & FileStamp(d.Path), h1, h2
        End If
    Next
    StampOf = Hex$(h1) & Hex$(h2) & "-"
End Function

Private Function FileStamp(ByVal Path As String) As String
    On Error Resume Next
    FileStamp = Path & "|" & FileLen(Path) & "|" & CDbl(FileDateTime(Path)) & "|"
End Function

Private Sub AddUp(ByVal Text As String, ByRef H1 As LongLong, ByRef H2 As LongLong)
    Dim k As Long, c As LongLong
    For k = 1 To Len(Text)
        c = AscW(Mid$(Text, k, 1)) And 65535
        H1 = (H1 * 1103515245 + c) Mod 2147483647
        H2 = (H2 * 1664525177 + c) Mod 2147483629
    Next
End Sub

Private Sub Made(ByVal Text As String, ByVal Code As Long)
    Dim w() As String, k As Long
    If Code = 0 Then
        mProblem = IIf(mLevel = 0, "", mProblem)
        On Error Resume Next
        If FileExists(mFile) Then Kill mFile
        Name NewFile() As mFile
        On Error GoTo 0
        StartIt
        Exit Sub
    End If
    If mLevel = 0 Then
        w = Split(Replace(Text, vbCrLf, vbLf), vbLf)
        mProblem = "the compiler ended with the code " & Code
        For k = 0 To UBound(w)
            If InStr(w(k), "error: ") > 0 Then mProblem = FilePart(w(k)): Exit For
        Next
    End If
    If mLevel < 2 Then mLevel = mLevel + 1: MakeIt: Exit Sub
    mTriedStamp = mStamp
    RaiseEvent Said("The controls are shown as boxes: " & mProblem)
End Sub

' The components of the group that the project uses and that have not been made. (F5 needs no made file, the host of the controls does.)
Private Function Unmade() As String
    Dim q As ProjectDoc, f As String
    For Each q In ComponentsOf(mProject)
        f = ComponentFile(q)
        If PathSeparator() = "/" Then f = Left$(f, Len(f) - 4) & ".so"
        If Not FileExists(JoinPath(q.Folder, f)) Then Unmade = Unmade & IIf(Unmade = "", "", ", ") & q.Name
    Next
End Function

Private Sub StartIt()
    Dim s As String, k As Long, f As String, names As Collection, n As Variant
    If Not mLink Is Nothing Then mLink.Finish
    Set mLink = New LiveLink
    ForgetAll
    mLastWords = ""
    s = mLink.Begin(mFile, mProject.Folder)
    If s <> "" Then mTriedStamp = mStamp: RaiseEvent Said("The controls are shown as boxes: " & s): Exit Sub
    If mLevel = 2 And mProblem <> "" Then
        If Unmade() <> "" Then
            RaiseEvent Said("The controls are shown as boxes until these projects of the group are made (Make on the File menu): " & Unmade())
        Else
            RaiseEvent Said("The project's own controls are shown as boxes: " & mProblem)
        End If
    Else
        RaiseEvent Said(mNote)
    End If
    ' the ones that came before it, but for those of an IDE that is there too
    Set names = New Collection
    On Error Resume Next
    For Each n In Array("", "new-")
        f = Dir$(JoinPath(FolderOf(), n & mProject.Name & "-*"))
        Do While f <> ""
            If f <> FilePart(mFile) Then If MakerOf(f) = ProcessNow() Or Not IsProcessThere(MakerOf(f)) Then names.Add f
            f = Dir$()
        Loop
    Next
    For Each n In names: Kill JoinPath(FolderOf(), n): Next
    On Error GoTo 0
    RaiseEvent Ready
End Sub

Private Sub ForgetAll()
    Dim k As Long
    For k = 0 To mTop: mSignOf(k) = "": Next
    mTop = 0
    mOweCount = 0
End Sub

' ---------------------------------------------------------------- questions and answers

' A number for a new control that Sign tells from others.
Public Function NewId(ByVal Sign As String) As Long
    Dim k As Long
    For k = 1 To mTop
        If mSignOf(k) = "" Then Exit For
    Next
    If k > UBound(mSignOf) Then ReDim Preserve mSignOf(0 To 2 * k)
    If k > mTop Then mTop = k
    mSignOf(k) = "=" & Sign
    NewId = k
End Function

Public Sub Drop(ByVal Id As Long)
    Dim q As PropertyBag
    If Id < 1 Or Id > mTop Or Not Runs Then Exit Sub
    Set q = New PropertyBag
    q.WriteProperty "do", "drop"
    q.WriteProperty "id", Id
    mLink.Ask q, False
    Paid Id, True
    mSignOf(Id) = ""
End Sub

Public Sub Ask(ByVal Q As PropertyBag, Optional ByVal IsAnswered As Boolean = True)
    If Not Runs Then Exit Sub
    mLink.Ask Q, IsAnswered
    If Not IsAnswered Then Exit Sub
    If mOweCount > UBound(mOwes) Then ReDim Preserve mOwes(0 To 2 * mOweCount)
    mOwes(mOweCount) = Q.ReadProperty("id")
    mOweCount = mOweCount + 1
End Sub

' Asks and waits for the answer; Nothing: there is none.
Public Function AskNow(ByVal Q As PropertyBag) As PropertyBag
    Dim t As Double
    If Not Runs Then Exit Function
    ' (what was asked before is answered first)
    t = Timer
    Do While mOweCount > 0 And Runs And Abs(Timer - t) < 5
        Tick
        PortSleep 1
    Loop
    If Not Runs Then Exit Function
    mGotId = Q.ReadProperty("id")
    Set mGot = Nothing
    Ask Q
    t = Timer
    Do While mGot Is Nothing And Runs
        Tick
        If mGot Is Nothing Then PortSleep 1
        If mPaging Then DoEvents
    Loop
    mGotId = 0
    Set AskNow = mGot
    Set mGot = Nothing
End Function

' The same for the dialog of property pages.
Public Function AskPages(ByVal Q As PropertyBag) As PropertyBag
    If mPaging Then Exit Function
    mPaging = True
    Set AskPages = AskNow(Q)
    mPaging = False
End Function

' The control Id has answered; All: it is gone.
Private Sub Paid(ByVal Id As Long, ByVal All As Boolean)
    Dim k As Long, n As Long, isOne As Boolean
    For k = 0 To mOweCount - 1
        If mOwes(k) = Id And (All Or Not isOne) Then
            isOne = True
        Else
            mOwes(n) = mOwes(k): n = n + 1
        End If
    Next
    mOweCount = n
End Sub

Private Sub mLink_Answered(ByVal A As PropertyBag, ByVal Look As StdPicture)
    Dim id As Long, k As Long
    If A.ReadProperty("do") = "last" Then mLastWords = A.ReadProperty("text", ""): Exit Sub
    id = A.ReadProperty("id", 0)
    ' (sizes that were overtaken have no answer: all of this control's before the last one)
    If A.ReadProperty("do") <> "look" Then Paid id, A.ReadProperty("do") = "size"
    If id = mGotId And A.ReadProperty("do") <> "look" And A.ReadProperty("do") <> "size" Then Set mGot = A
    RaiseEvent Answered(id, A, Look)
End Sub

Private Sub mLink_Gone(ByVal Code As Long)
    Fallen IIf(mLastWords = "", "ended the program that shows it (code " & Code & ")", "stopped with """ & mLastWords & """")
End Sub

' The program is gone, or was stopped as it did not answer: the control whose turn it was is the one to blame, else the one that owes the oldest answer.
Private Sub Fallen(ByVal What As String)
    Dim s As String, w() As String, k As Long
    k = mLink.BusyWith
    If k > mTop Then k = 0
    If k = 0 And mOweCount > 0 Then k = mOwes(0)
    If k > 0 Then
        s = mSignOf(k)
        If s <> "" Then
            w = Split(Mid$(s, 2) & "||", "|")
            If Not IsBad(Mid$(s, 2)) Then mBad.Add 1, s
            If Not IsBad(w(1)) Then
                ' (the second one of a class: it is the code, not the values of one control)
                If IsBad("?" & w(1)) Then mBad.Add 1, "=" & w(1) Else mBad.Add 1, "=?" & w(1)
            End If
            mNote = "The control " & w(0) & " " & What & ". It is shown as a box until its code or its properties change."
            RaiseEvent Said(mNote)
        End If
    Else
        mEnds = mEnds + 1
    End If
    ForgetAll
    RaiseEvent Lost
    If mEnds > 3 Then
        mTriedStamp = mStamp
        RaiseEvent Said("The controls are not shown live any more: their program ended " & mEnds & " times.")
    Else
        StartIt
    End If
End Sub

' A control that cannot be made at all: it is not asked for again until something changes.
Public Sub GiveUpOn(ByVal Id As Long, ByVal Sign As String)
    mSignOf(Id) = ""
    If Not IsBad(Sign) Then mBad.Add 1, "=" & Sign
End Sub

Public Function IsBad(ByVal Sign As String) As Boolean
    Dim v As Variant
    On Error GoTo None
    v = mBad("=" & Sign)
    IsBad = True
    Exit Function
None:
    If InStr(Sign, "|") > 0 Then Resume Whole
    Exit Function
Whole:
    IsBad = IsBad(Split(Sign, "|")(1))
End Function

' From the main window's timers.
Public Sub Tick()
    Dim said As String, code As Long
    If mJob.Runs Then
        If mJob.Done(said, code) Then Made said, code
    Else
        mJob.Tidy
    End If
    If mLink Is Nothing Then Exit Sub
    If Not mLink.Runs Then Exit Sub
    mLink.Poll 25
    If Not mPaging And mLink.Silent > WAIT_LONG And mOweCount > 0 Then
        mLink.Finish
        Fallen "does not answer"
    End If
End Sub

Public Sub Finish()
    If mJob.Runs Then mJob.Cancel
    mJob.Tidy
    If Not mLink Is Nothing Then mLink.Finish
    ForgetAll
    mStamp = ""
End Sub

' ---------------------------------------------------------------- the last pictures: a form that is opened again shows them at once

Public Sub KeepLook(ByVal Key As String, ByVal Look As StdPicture)
    On Error Resume Next
    mLooks.Remove Key
    If Err.Number <> 0 Then mLookKeys.Add Key
    On Error GoTo 0
    mLooks.Add Look, Key
    If mLookKeys.Count > 500 Then mLooks.Remove mLookKeys(1): mLookKeys.Remove 1
End Sub

Public Function LookFor(ByVal Key As String) As StdPicture
    On Error GoTo None
    Set LookFor = mLooks(Key)
None:
End Function

Private Sub Class_Terminate()
    Finish
End Sub
