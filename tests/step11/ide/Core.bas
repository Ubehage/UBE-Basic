Attribute VB_Name = "Core"
' Tests the parts of the IDE that have no window: Core <folder with sources>. It reads files only.
Option Explicit

' (the compiler's Driver has it: where a form's pictures are read from)
Public Function PieceAt(ByVal Path As String) As String
    PieceAt = Path
End Function
Private mGood As Long
Private mWrong As Long
Private mFiles As Long
Private mSame As Long
Private mLines As Long
Private mFormatted As Long
Private mTold As Long

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Ok Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What
End Sub

Public Sub Main()
    Console.Show
    Buffers
    Speed
    Tidying
    Projects
    Walk Command$
    Check "files the same after reading and writing: " & mSame & " of " & mFiles, mSame = mFiles And mFiles > 0
    Console.WriteLine mFiles & " files, " & mLines & " lines, tidying would change " & mFormatted & ", LineCheck objects to " & mTold
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

Private Sub Buffers()
    Dim b As TextBuffer, l As Long, c As Long, k As Long, texts(0 To 400) As String, el As Long, ec As Long, l2 As Long, c2 As Long, s As String
    Set b = New TextBuffer
    b.Take "one" & vbCrLf & "two" & vbLf & "three" & vbCr & "four"
    Check "4 lines", b.Count = 4 And b.Item(1) = "two" And b.Item(2) = "three" And b.Item(3) = "four"
    Check "mixed line ends are kept", b.Whole() = "one" & vbCrLf & "two" & vbLf & "three" & vbCr & "four"
    b.Take ""
    Check "an empty text", b.Count = 1 And b.Whole() = ""
    b.Take "a" & vbCrLf
    Check "a last line end", b.Count = 2 And b.Whole() = "a" & vbCrLf
    b.Mark(0) = 2
    b.Change 0, 0, 0, 0, "new" & vbCrLf, el, ec
    Check "a mark goes with its line", b.Mark(1) = 2 And b.Mark(0) = 0 And el = 1 And ec = 0
    Rnd -1: Randomize 7
    b.Take "alpha beta" & vbCrLf & "gamma" & vbCrLf & vbCrLf & "delta epsilon"
    texts(0) = b.Whole()
    For k = 1 To 400
        l = Int(Rnd * b.Count): c = Int(Rnd * (Len(b.Item(l)) + 1))
        l2 = l + Int(Rnd * 3): If l2 >= b.Count Then l2 = b.Count - 1
        c2 = Int(Rnd * (Len(b.Item(l2)) + 1)): If l2 = l And c2 < c Then c2 = c
        s = Choose(1 + Int(Rnd * 5), "x", "", "yy" & vbCrLf & "z", vbCrLf, "long text" & vbCrLf & vbCrLf & "q")
        b.Change l, c, l2, c2, s & k
        texts(k) = b.Whole()
    Next
    For k = 399 To 0 Step -1
        If Not b.Undo(l, c) Then Exit For
        If b.Whole() <> texts(k) Then Exit For
    Next
    Check "400 changes undone", k = -1 And Not b.Dirty And Not b.CanUndo
    For k = 1 To 400
        If Not b.Redo(l, c) Then Exit For
        If b.Whole() <> texts(k) Then Exit For
    Next
    Check "and done again", k = 401
    b.Take "": b.Change 0, 0, 0, 0, "a", l, c, True: b.Change 0, 1, 0, 1, "b", l, c, True
    Check "typing is one step", b.Undo(l, c) And b.Whole() = ""
    b.BeginGroup: b.Change 0, 0, 0, 0, "x": b.Change 0, 1, 0, 1, "y": b.EndGroup
    Check "a group is one step", b.Undo(l, c) And b.Whole() = "" And Not b.Dirty
End Sub

Private Sub Speed()
    Dim b As TextBuffer, s As String, k As Long, t As Double, l As Long, c As Long
    s = Replace(Space$(20000), " ", "    value = value + other * 2      ' a comment" & vbCrLf)
    Set b = New TextBuffer
    t = Timer
    b.Take s
    Console.WriteLine "20,000 lines taken in " & Format$((Timer - t) * 1000, "0") & " ms"
    t = Timer
    For k = 1 To 1000
        b.Change 5, 0, 5, 0, vbCrLf, l, c
    Next
    Console.WriteLine "a new line near the start: " & Format$((Timer - t), "0.000") & " ms"
    Check "fast enough", Timer - t < 2
    t = Timer
    s = b.Whole()
    Console.WriteLine "the whole text: " & Format$((Timer - t) * 1000, "0") & " ms"
End Sub

' The lines of a project file: where new ones go, the section [UBE], and taking lines out.
Private Sub Projects()
    Dim p As ProjectDoc, s As String, f As String, k As Long, top As String
    f = JoinPath(Environ$(IIf(PathSeparator() = "/", "HOME", "TEMP")), "ube-core-test.vbp")
    top = "Type=Exe" & vbCrLf & "Startup=""Sub Main""" & vbCrLf & "Name=""One""" & vbCrLf & "MajorVer=1" & vbCrLf & "MinorVer=0" & vbCrLf & "RevisionVer=0" & vbCrLf & "ServerSupportFiles=0" & vbCrLf
    s = top & "CompilationType=0" & vbCrLf & vbCrLf & "[MS Transaction Server]" & vbCrLf & "AutoRefresh=1" & vbCrLf
    Check "a project is written", SaveText(f, s, k) = ""
    Set p = New ProjectDoc
    Check "and read", p.Load(f, s) = ""
    s = p.FileText()
    p.PutSetting "VersionProductName", "A ""good"" one", True
    p.PutSetting "VersionComments", "mine", True
    Check "version lines stand where VB6 has them", p.FileText() = Replace(s, "CompilationType", "VersionComments=""mine""" & vbCrLf & "VersionProductName=""A """"good"""" one""" & vbCrLf & "CompilationType")
    Check "and are read", p.Setting("VersionProductName") = "A ""good"" one" And p.Setting("versioncomments") = "mine"
    p.RemoveSetting "VersionProductName": p.RemoveSetting "VersionComments"
    Check "taken out again", p.FileText() = s
    p.PutSetting "Console", "Yes", False
    p.PutSetting "Library", "mylib", True
    Check "UBE's keys are in their section", p.FileText() = s & "[UBE]" & vbCrLf & "Console=Yes" & vbCrLf & "Library=""mylib""" & vbCrLf
    p.PutSetting "HelpFile", "a.chm", True
    Check "VB6's are not", InStr(p.FileText(), "Startup=""Sub Main""" & vbCrLf & "HelpFile=""a.chm""" & vbCrLf) > 0
    Check "they count", p.Setting("Console") = "Yes" And p.Setting("Library") = "mylib" And p.Setting("AutoRefresh") = ""
    p.PutSetting "Console", "No", False
    Check "one line for each", p.Setting("Console") = "No" And InStr(p.FileText(), "Yes") = 0
    ' a .ube has them above; saved as a .vbp they go down
    Set p = New ProjectDoc
    p.Make "Exe", "Two", FolderPart(f), True
    p.PutSetting "Library", "mylib", True
    p.PutSetting "VersionComments", "mine", True
    Check "a .ube has no section", InStr(p.FileText(), "[") = 0 And p.Setting("Library") = "mylib"
    p.Move f
    s = p.FileText()
    Check "a .vbp has one", Right$(s, 37) = "[UBE]" & vbCrLf & "Console=Yes" & vbCrLf & "Library=""mylib""" & vbCrLf And InStr(s, "Console") > InStr(s, "[UBE]")
    Kill f
End Sub

Private Sub T(ByVal Before As String, ByVal After As String)
    Dim n As NameBook, r As String
    Set n = New NameBook
    n.Add "MyValue": n.Add "Print1": n.Add "MsgBox"
    r = TidyLine(Before, n)
    Check "tidy [" & Before & "] gives [" & r & "], not [" & After & "]", r = After
End Sub

Private Sub Tidying()
    T "dim a as integer,b as string", "Dim a As Integer, b As String"
    T "  if a=1and b<>-2then msgbox ""if a=1"",vbokonly", "  If a = 1 And b <> -2 Then MsgBox ""if a=1"", vbokonly"
    T "myvalue=myvalue+1'count", "MyValue = MyValue + 1'count"
    T "x = -1 : y=a - -b", "x = -1: y = a - -b"
    T "Dim a      As Long      ' why", "Dim a      As Long      ' why"
    T "call foo(a,(b+c)*2,name:=3)", "Call foo(a, (b + c) * 2, name:=3)"
    T "print #1,a;b", "Print #1, a; b"
    T "?a", "Print a"
    T "for i=1to 10 step 2", "For i = 1 To 10 Step 2"
    T "rem  as it is", "rem  as it is"
    T "x = &hff& + 1e5", "x = &HFF& + 1e5"
    T "with a.b(1).c", "With a.b(1).c"
    T " .text=""a""&b&""c""", " .text = ""a"" & b & ""c"""
    T "on error goto 0", "On Error GoTo 0"
    T "private declare function f lib ""a""alias""b""(byval x as long)as long", "Private Declare Function f Lib ""a"" Alias ""b"" (ByVal x As Long) As Long"
    T "  ", ""
    T "foo -1", "foo -1"
    T "a.b(1).c , 2", "a.b(1).c , 2"
    T "a.c (1+2)*3", "a.c (1 + 2) * 3"
    T "x.Line (1,2)-(3,4),5,BF", "x.Line (1, 2)-(3, 4), 5, BF"
    T "x=&h10^+2^3", "x = &H10^ + 2 ^ 3"
    T "name=1: line = 2", "name = 1: line = 2"
    T "x = a-1", "x = a - 1"
    T "x = a -1", "x = a - 1"
    T "x=-5&&", "x = -5&&"
    T "if n=3 then a.show &17 else x = s &17", "If n = 3 Then a.show &17 Else x = s & 17"
    T "x = n^+1+k^ 2+a^(1)+&17", "x = n^ + 1 + k ^ 2 + a^(1) + &17"
    T "here:", "here:"
    Check "a mistake is told", LineProblem("x = = 2", True) <> ""
    Check "and one in a call", LineProblem("If a Then b = (1", True) <> ""
    Check "none in a right line", LineProblem("If a Then", True) = "" And LineProblem("Next i", True) = ""
    Check "none in a procedure on one line", LineProblem("Private Sub A(): b = 1: End Sub", False) = ""
End Sub

Private Sub Walk(ByVal Folder As String)
    Dim names As Collection, f As String, v As Variant
    Set names = New Collection
    f = Dir$(Folder & "/*", vbDirectory)
    Do While f <> ""
        If Left$(f, 1) <> "." Then names.Add f
        f = Dir$()
    Loop
    For Each v In names
        f = Folder & "/" & v
        If (GetAttr(f) And vbDirectory) <> 0 Then
            Walk f
        Else
            Select Case Extension(f)
            Case "bas", "cls", "frm", "ctl", "pag", "dob", "vbp", "ube", "vbg": OneFile f
            End Select
        End If
    Next
End Sub

Private Sub OneFile(ByVal Path As String)
    Dim b() As Byte, b2() As Byte, n As Long, n2 As Long, k As Long, d As ModuleDoc, p As ProjectDoc, enc As Long, text As String, missing As String, ext As String
    n = ReadBytesFile(Path, b)
    mFiles = mFiles + 1
    ext = Extension(Path)
    If ext = "vbp" Or ext = "ube" Then
        Set p = New ProjectDoc
        If p.Load(Path, missing) <> "" Then Console.WriteLine Path: Exit Sub
        text = p.FileText()
        text = LoadText(Path, enc)
        If p.FileText() <> text Then Console.WriteLine Path & ": the text differs": Exit Sub
        p.PutSetting "Name", p.Setting("Name"), True
        If p.Dirty Then Console.WriteLine Path & ": changed by nothing": Exit Sub
    ElseIf ext = "vbg" Then
        text = LoadText(Path, enc)
    Else
        Set d = New ModuleDoc
        d.Path = Path
        If d.OpenText() <> "" Then Console.WriteLine Path: Exit Sub
        text = d.FileText()
        enc = d.Buffer.Encoding
        Lines d
    End If
    n2 = EncodeText(text, enc, b2)
    If n2 <> n Then Console.WriteLine Path & ": " & n & " bytes became " & n2: Exit Sub
    For k = 0 To n - 1
        If b(k) <> b2(k) Then Console.WriteLine Path & ": byte " & k: Exit Sub
    Next
    mSame = mSame + 1
End Sub

Private Sub Lines(ByVal D As ModuleDoc)
    Dim k As Long, s As String, r As String, inside As Boolean, carried As Boolean, whole As String, first As Long, problem As String, quiet As Boolean, inAsm As Boolean, block As Boolean
    quiet = InStr(LCase$(Replace(D.Path, "\", "/")), "/old-cases/") > 0          ' (many of them have mistakes that are meant)
    If quiet Then If mFiles Mod 20 > 0 Then Exit Sub
    For k = 0 To D.Buffer.Count - 1
        s = D.Buffer.Item(k)
        mLines = mLines + 1
        If LCase$(Trim$(s)) = "end asm" Then inAsm = False
        If Not inAsm Then
            r = TidyLine(s, Nothing, carried)
            If r <> RTrim$(s) And Not quiet Then
                mFormatted = mFormatted + 1
                If mFormatted <= 40 Then Console.WriteLine "  " & FilePart(D.Path) & " [" & Trim$(s) & "] -> [" & Trim$(r) & "]"
            End If
            If Replace(LCase$(r), " ", "") <> Replace(LCase$(s), " ", "") And InStr(s, "?") = 0 Then Check "tidying changed " & s, Replace(Replace(LCase$(r), " ", ""), vbTab, "") = Replace(Replace(LCase$(s), " ", ""), vbTab, "")
            If whole = "" Then whole = s Else whole = whole & vbCrLf & s
            If Not GoesOn(s) Then
                If IsProcEnd(whole) Then inside = False
                problem = LineProblem(whole, inside)
                If ProcStart(whole) <> "" Then inside = True
                If problem <> "" And Not quiet Then mTold = mTold + 1: If mTold <= 60 Then Console.WriteLine "  " & FilePart(D.Path) & "(" & (k + 1) & ") " & problem & ": " & Trim$(s)
                whole = ""
            End If
            carried = GoesOn(s) And (carried Or EndsInComment(s))
        End If
        If LCase$(Left$(Trim$(s) & " ", 4)) = "asm " Then inAsm = True
    Next
End Sub
