Attribute VB_Name = "Desk"
' The IDE's core without a window: Desk <empty folder> [rounds] [seed]. A program is started and stopped, its text is changed at random, and it goes on with the
' changes. After each round it must print what a program does that is made afresh from the same text, and stand in the line where the editor shows it.
Option Explicit

#If Linux Then
Private Declare Function CSetEnv Lib "libc.so.6" Alias "setenv" (ByVal Name As LongPtr, ByVal Value As LongPtr, ByVal Over As Long) As Long
#Else
Private Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal Name As LongPtr, ByVal Value As LongPtr) As Long
#End If

Private Const PROCS As Long = 5
Private mGood As Long, mWrong As Long
Private mAt As String
Private mDesk As RunDesk                 ' the program that is changed,
Private mDoc As ModuleDoc
Private mFresh As RunDesk                ' and the one that is made from the same text
Private mNo As Long                      ' counts the names and the checks
Private mLog As String                   ' what was changed in this round
Private mExpects As String               ' what the judge must say about it, "": nothing
Private mAsks As Long, mTakes As Long, mMid As Long
Private mAmid As Boolean                 ' the text has changed while the compiler worked

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Ok Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & vbCrLf & "   after: " & mLog
End Sub

Public Sub Main()
    Dim w() As String, rounds As Long, k As Long, t As Double
    If Left$(Command$, 5) = "-ube " Then RunCommand Mid$(Command$, 6): Exit Sub
    Console.Show
    w = Split(Replace(Command$, """", "") & "  ", " ")
    mAt = FullPath(CurDir$, w(0))
    If Not FolderExists(mAt) Then MakeFolder mAt
    StateAt mAt
    rounds = 20
    If Val(w(1)) > 0 Then rounds = Val(w(1))
    Rnd -1: Randomize IIf(Val(w(2)) > 0, Val(w(2)), 1)
    MakeFolder JoinPath(mAt, "fresh")
    PutProject mAt, FirstText()
    Set Work = New Session
    Check "opened", Work.OpenFile(JoinPath(mAt, "P.ube"), "") = ""
    Set mDoc = Work.DocNamed(Work.Startup, "M")
    Check "read", mDoc.OpenText() = ""
    mDoc.Buffer.Mark(LineWith("b = ""x""")) = 2
    Set mDesk = New RunDesk: Set mFresh = New RunDesk
    StartIt
    For k = 1 To rounds
        Round1 k
        If mWrong > 3 Then Exit For
    Next
    mDesk.EndAndWait
    mDesk.Tick: mDesk.Tidy: mFresh.Tick: mFresh.Tidy
    Console.WriteLine rounds & " rounds, " & mAsks & " restarts asked by the judge, " & mTakes & " changes taken by the program, " & mMid & " changes while the compiler worked"
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

' (each of the two programs has one of its own: an IDE knows only one RunDesk)
Private Sub StateAt(ByVal Folder As String)
    Dim rc As Long, s As String
    s = JoinPath(Folder, "state")
    If Not FolderExists(s) Then MakeFolder s
#If Linux Then
    Dim a() As Byte, b() As Byte
    a = CText("XDG_STATE_HOME"): b = CText(s)
    rc = CSetEnv(VarPtr(a(0)), VarPtr(b(0)), 1)
#Else
    rc = SetEnvironmentVariableW(StrPtr("LOCALAPPDATA"), StrPtr(s))
#End If
End Sub

Private Sub PutProject(ByVal Folder As String, ByVal Text As String)
    WriteText JoinPath(Folder, "P.ube"), Replace("Type=Exe/Module=M; M.bas/Startup=""Sub Main""/Name=""P""/", "/", vbCrLf)
    WriteText JoinPath(Folder, "M.bas"), Text
End Sub

' Main runs for ever; Pause stands at Stop; Probe sets all to what it was and prints what the procedures P1 to P5 make of it.
Private Function FirstText() As String
    Dim s As String, k As Long
    s = "Attribute VB_Name = ""M""/Option Explicit/Const K = 3/#If Win64 = 0 And Linux = 0 Then/Public Kind As Long/#Else/Public Kind As String/#End If/Private Type Pair/    A As Long/    B As String/End Type/"
    For k = 1 To PROCS
        s = s & "Public V" & k & " As Long/Public S" & k & " As String/"
    Next
    s = s & "Private Both As Pair/Private Round As Long//Sub Main()/    Dim began As Long/    Do/        Round = Round + 1/        Probe/        Pause Round/    Loop While Round < 100000/End Sub//" & _
        "Private Sub Pause(ByVal N As Long)/    Dim a As Long, b As String/    a = N/    Stop/    b = ""x"" & a/End Sub//Private Sub Probe()/    Dim all As Long, t As String/"
    For k = 1 To PROCS
        s = s & "    V" & k & " = " & k & ": S" & k & " = """"/"
    Next
    s = s & "    Both.A = 1: Both.B = ""b"": Kind = """"/"
    For k = 1 To PROCS
        s = s & "    all = all + P" & k & "(" & k * 10 & "): t = t & "","" & V" & k & " & S" & k & "/"
    Next
    s = s & "    Debug.Print ""probe ""; all; t; Both.A; Both.B; Kind/End Sub//"
    For k = 1 To PROCS
        s = s & "Public Function P" & k & "(ByVal X As Long) As Long/    Dim q As Long/    q = X * K + V" & k & "/    V" & k & " = Abs(q) Mod 97/    S" & k & " = Left$(S" & k & " & q, 20)/    P" & k & " = q/End Function//"
    Next
    FirstText = Replace(s, "/", vbCrLf)
End Function

Private Function LineWith(ByVal Text As String) As Long
    Dim k As Long
    LineWith = -1
    For k = 0 To mDoc.Buffer.Count - 1
        If InStr(mDoc.Buffer.Item(k), Text) > 0 Then LineWith = k: Exit Function
    Next
End Function

' Until D is stopped, or ended; False: it takes more than two minutes. Now and then the text changes while the compiler works, as a live control in the
' designer may do: the head of the file gets a line more, and a procedure another statement.
Private Function Comes(ByVal D As RunDesk) As Boolean
    Dim t As Double, k As Long, amid As Boolean
    t = Timer
    mAmid = False
    If D Is mDesk And Rnd < 0.4 Then amid = True
    Do
        D.Tick
        If D.State = dskBreak Or D.State = dskDesign Then Comes = True: Exit Function
        k = k + 1
        If amid And k = 20 And D.State = dskCompiling Then
            mNo = mNo + 1: mMid = mMid + 1
            mDoc.PutLines mDoc.Buffer.Head & "Attribute VB_Note" & mNo & " = ""x""" & vbCrLf
            mLog = mLog & "meanwhile: "
            Insert Somewhere(False), "    q = q + " & mNo & " '+"
            mAmid = True
        End If
        PortSleep 5
    Loop While Abs(Timer - t) < 120
End Function

Private Sub StartIt()
    MainWindow.Printed = ""
    mDesk.Start False
    Check "started: " & MainWindow.Messages & MainWindow.Said, Comes(mDesk) And mDesk.State = dskBreak
    StandsAt "Stop", "after the start"
End Sub

' The program stands in the line with Text, where the editor shows it, and nowhere else.
Private Sub StandsAt(ByVal Text As String, ByVal What As String)
    Dim l As Long
    If MainWindow.AtDoc Is Nothing Then Check What & ": it stands nowhere (" & MainWindow.Said & ")", False: Exit Sub
    l = mDoc.Buffer.LineShown(MainWindow.AtLine)
    Check What & ": it stands in [" & mDoc.Buffer.Item(l) & "], not in " & Text, Trim$(mDoc.Buffer.Item(l)) = Text
End Sub

' What the check behind the editor says of the text, and the judge.
Private Function Judged(ByRef Said As String) As String
    Dim mark As Long, found As Compilation
    mNo = mNo + 1
    If Not CheckBegin(Work.Startup, mNo, mDesk.DeclaresOf(Work.Startup)) Then Said = "no check": Exit Function
    Do Until CheckDone(Said, mark, found, Judged)
        PortSleep 2
    Loop
End Function

Private Sub Round1(ByVal No As Long)
    Dim k As Long, n As Long, problems As String, said As String, w() As String, v As Variant, lines As String, had As String, l As Long, text As String, steps As Long
    mLog = "": mExpects = ""
    n = 1 + Int(Rnd * 5)
    For k = 1 To n
        steps = mDoc.Buffer.StepsDone: text = mDoc.Buffer.Whole()
        Edit1
    Next
    If mDoc.Buffer.StepsDone > steps And Rnd < 0.3 Then
        Do While mDoc.Buffer.StepsDone > steps: mDoc.Buffer.Undo l, k: Loop
        mLog = mLog & "undo; ": mExpects = "?"
        Check "round " & No & ": undone", mDoc.Buffer.Whole() = text
    End If
    problems = Judged(said)
    Check "round " & No & ": the text has mistakes: " & said, InStr(said, ": error: ") = 0
    If mExpects <> "?" Then Check "round " & No & ": the judge says [" & problems & "] and not [" & mExpects & "]", (problems = "") = (mExpects = "") And InStr(problems, mExpects) > 0 Or problems = "" And mExpects = ""
    Do While problems <> ""
        mAsks = mAsks + 1
        w = Split(Split(problems, vbLf)(0), vbTab)
        ' Cancel: the statements are as the program has them
        lines = ""
        For Each v In Split(w(1), ",")
            l = mDoc.Buffer.LineOf(mDoc.LineMeant(Val(v), True))
            If l >= 0 Then lines = lines & IIf(lines = "", "", ",") & l
        Next
        text = mDoc.Buffer.Whole()
        mDoc.Buffer.PutLinesBack lines, w(2)
        Check "round " & No & ": taken back", mDoc.Buffer.Whole() <> text
        had = problems
        problems = Judged(said)
        Check "round " & No & ": taken back, and it is said again: " & problems, problems <> had And InStr(said, ": error: ") = 0
        If problems = had Then Exit Do
    Loop
    ' the program goes on with it: first to the breakpoint, which went with its line
    MainWindow.Why = "": MainWindow.Answer = 1: had = mDoc.FileText()
    mDesk.GoOn "go"
    If Not Comes(mDesk) Then Check "round " & No & ": it does not stop", False: mWrong = 99: Exit Sub
    If MainWindow.Why <> "" Then
        ' (it has started again)
        Check "round " & No & ": the compiler refuses what the judge did not see: " & MainWindow.Why, False
        StandsAt "Stop", "round " & No & ", started again"
    Else
        mTakes = mTakes + 1
        StandsAt "b = ""x"" & a", "round " & No & ", the breakpoint" & MainWindow.Messages
        MainWindow.Printed = ""
        had = mDoc.FileText()
        mDesk.GoOn "go"
        If Not Comes(mDesk) Then Check "round " & No & ": it does not stop again", False: mWrong = 99: Exit Sub
        StandsAt "Stop", "round " & No
    End If
    text = MainWindow.Printed
    Check "round " & No & ": the program has " & IIf(mAmid, "the text that came meanwhile", "changed code"), mDoc.Buffer.IsOther = mAmid
    Check "round " & No & ": a program that is made afresh prints [" & Afresh(had) & "], the changed one [" & text & "]", MainWindow.Printed = text And text <> ""
End Sub

' What a new program from the same text prints until it stops.
Private Function Afresh(ByVal Text As String) As String
    Dim was As Session
    PutProject JoinPath(mAt, "fresh"), Text
    Set was = Work
    Set Work = New Session
    Work.OpenFile JoinPath(JoinPath(mAt, "fresh"), "P.ube"), ""
    StateAt JoinPath(mAt, "fresh")
    MainWindow.Printed = ""
    mFresh.Start False
    If Not Comes(mFresh) Then mWrong = 99
    Afresh = MainWindow.Printed
    If mFresh.State = dskDesign Then Afresh = MainWindow.Messages
    mFresh.EndAndWait
    StateAt mAt
    Set Work = was
End Function

' ---------------------------------------------------------------- the changes

Private Sub Insert(ByVal L As Long, ByVal Text As String)
    mDoc.Buffer.Change L, 0, L, 0, Text & vbCrLf
    mLog = mLog & "+[" & Text & "]; "
End Sub

Private Sub Becomes(ByVal L As Long, ByVal Text As String)
    mLog = mLog & "[" & mDoc.Buffer.Item(L) & "] > [" & Text & "]; "
    ' (as somebody types: only what differs)
    Dim s As String, a As Long, b As Long
    s = mDoc.Buffer.Item(L)
    Do While a < Len(s) And a < Len(Text)
        If Mid$(s, a + 1, 1) <> Mid$(Text, a + 1, 1) Then Exit Do
        a = a + 1
    Loop
    Do While b < Len(s) - a And b < Len(Text) - a
        If Mid$(s, Len(s) - b, 1) <> Mid$(Text, Len(Text) - b, 1) Then Exit Do
        b = b + 1
    Loop
    mDoc.Buffer.Change L, a, L, Len(s) - b, Mid$(Text, a + 1, Len(Text) - a - b)
End Sub

' A line of P1 to P5 that a statement may come before, and (Tagged) one that such a change has brought; -1: there is none.
Private Function Somewhere(ByVal Tagged As Boolean) As Long
    Dim k As Long, n As Long, l() As Long, isIn As Boolean, s As String
    ReDim l(0 To mDoc.Buffer.Count)
    For k = 0 To mDoc.Buffer.Count - 1
        s = mDoc.Buffer.Item(k)
        If InStr(s, "  q = X *") > 0 Then isIn = True: GoTo Further
        If Left$(s, 3) = "End" Then isIn = False
        If isIn And (Not Tagged Or Right$(s, 2) = "'+") Then l(n) = k: n = n + 1
Further:
    Next
    If n = 0 Then Somewhere = -1 Else Somewhere = l(Int(Rnd * n))
End Function

Private Sub Edit1()
    Dim l As Long, k As Long, s As String, e As Long, name As String, a As Long
    Dim b As TextBuffer
    Set b = mDoc.Buffer
    mNo = mNo + 1
    name = "N" & mNo
    l = Somewhere(False)
    k = 1 + Int(Rnd * PROCS)
    Select Case Int(Rnd * 19)
    Case 0: Insert l, "    q = q + " & Int(Rnd * 100) & " '+"
    Case 1: Insert l, "    If q Mod 2 = 0 Then q = q + K Else V" & k & " = V" & k & " + 1 '+"
    Case 2: Insert l, "    S" & k & " = S" & k & " & Chr$(65 + Abs(q) Mod 26) '+"
    Case 3: Insert l, "    Dim " & name & " As Long: " & name & " = q * 2: q = q - " & name & " \ 3 '+"
    Case 4
        Insert LineWith("Private Both"), "Public " & name & " As " & Choose(1 + Int(Rnd * 3), "Long", "Double", "Variant")
        Insert Somewhere(False), "    " & name & " = q: q = q + " & name & " '+"
    Case 5
        Insert LineWith("Private Sub Probe"), "Private Function " & name & "(ByVal A As Long) As Long" & vbCrLf & "    " & name & " = A * 2 + V" & k & vbCrLf & "End Function" & vbCrLf
        Insert Somewhere(False), "    q = q + " & name & "(q Mod 1000) '+"
    Case 6
        ' a procedure is cut and put in before another
        l = LineWith("Function P" & k & "(")
        e = l
        Do While b.Item(e) <> "End Function": e = e + 1: Loop
        s = b.Part(l, 0, e + 1, 0)
        b.Change l, 0, e + 1, 0, ""
        l = LineWith(IIf(Rnd < 0.5, "Private Sub Pause", "Sub Main()"))
        b.Change l, 0, l, 0, s
        mLog = mLog & "P" & k & " moved; "
    Case 7, 8
        l = Somewhere(True)
        If l >= 0 Then mLog = mLog & "-[" & b.Item(l) & "]; ": b.Change l, 0, l + 1, 0, ""
    Case 9
        l = Somewhere(True)
        If l >= 0 Then Becomes l, Replace(b.Item(l), " '+", ": q = q Xor " & Int(Rnd * 50) & " '+")
    Case 10: l = LineWith("Const K ="): Becomes l, "Const K = " & 1 + Int(Rnd * 9)
    Case 11
        ' a remark in the #Else part, which once asked for a restart
        l = LineWith("Public Kind As String"): Becomes l, "Public Kind As String ' " & mNo
    Case 12: Insert l, "    Static " & name & " As Long: " & name & " = q: q = q + " & name & " '+"
    Case 13
        ' in the procedure that runs, before and after the line where it stands
        l = LineWith("    Stop") + Int(Rnd * 2)
        Insert l, "    a = a + " & mNo & " '-"
    Case 14: Insert LineWith("Private Sub Pause") + 1, "    Dim " & name & " As String"
    Case 15
        Insert LineWith("Private Type Pair"), "' " & mNo
    Case 16
        If Rnd < 0.5 Then
            l = LineWith("Public V" & k & " As Long"): Becomes l, "Public V" & k & " As Double": Expect "the declaration of V" & k & " has changed"
        Else
            l = LineWith("Dim a As Long, b As String"): Becomes l, "    Dim a As Double, b As String": Expect "the declaration of a has changed"
        End If
    Case 17
        l = LineWith("    A As Long"): Insert l + 1, "    C" & mNo & " As Long": Expect "the Type Pair has changed"
    Case 18
        l = LineWith("Public S" & k & " As String")
        b.Change l, 0, l + 1, 0, "": Insert LineWith("Private Both"), "Public S" & k & " As Variant": Expect "the declaration of S" & k & " has changed"
    End Select
End Sub

Private Sub Expect(ByVal What As String)
    If mExpects = "" Then mExpects = What
End Sub
