Attribute VB_Name = "Copies"
' The project's copies of procedures of the library, as the IDE makes them (ide/OwnCopies.bas), without its windows.
'   Copies <std-lib> <an empty folder>      leaves a project Used.ube there, for the compiler
Option Explicit
Private mGood As Long, mWrong As Long

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Ok Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What
End Sub

Public Sub Main()
    Dim w() As String
    Console.Show
    w = Split(Command$, " ")
    If UBound(w) < 1 Then Console.WriteLine "Copies <std-lib> <an empty folder>": Exit Sub
    Texts
    Project w(0), w(1)
    OldProject w(0), w(1)
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

' PutText1: random changes give exactly the wanted text, and one Undo the old one.
Private Sub Texts()
    Dim d As ModuleDoc, n As Long, k As Long, was As String, t As String, w() As String, at As Long, out As String
    Rnd -1: Randomize 5
    Set d = New ModuleDoc
    d.Kind = "module": d.CopyOf = "X.bas"
    d.TakeText "Attribute VB_Name = ""M""" & vbCrLf & Body(1) & Body(2) & Body(3) & Body(4), 0
    For n = 1 To 400
        was = d.FileText()
        w = Split(was, vbCrLf)
        out = w(0)
        For k = 1 To UBound(w)
            Select Case Int(Rnd * 14)
            Case 0: If InStr(w(k), "Sub") = 0 And w(k) <> "" Then w(k) = "    ' " & n: out = out & vbCrLf & w(k)
            Case 1: If w(k) = "End Sub" Then out = out & vbCrLf & w(k) & vbCrLf & vbCrLf & Replace(Body(n + 10), vbCrLf & "End Sub" & vbCrLf, vbCrLf & "End Sub") Else out = out & vbCrLf & w(k)
            Case 2: If Left$(w(k), 9) = "Attribute" Then out = out & vbCrLf & Replace(w(k), "= """, "= ""0") Else out = out & vbCrLf & w(k)
            Case Else: out = out & vbCrLf & w(k)
            End Select
        Next
        If Len(out) > 6000 Then out = "Attribute VB_Name = ""M""" & vbCrLf & Body(n) & Body(n + 1)
        PutText1 d, out
        t = d.FileText()
        If t <> out Then
            Check "change " & n, False
            Write1 "was.txt", was: Write1 "want.txt", out: Write1 "got.txt", t
            Exit For
        End If
        If n Mod 3 = 0 And out <> was Then
            d.Buffer.Undo k, at
            If d.FileText() <> was Then Check "undo " & n, False: Exit For
            d.Buffer.Redo k, at
            If d.FileText() <> out Then Check "redo " & n, False: Exit For
        End If
    Next
    Check "400 changes", n = 401
End Sub

Private Function Body(ByVal N As Long) As String
    Body = "Public Sub P" & N & "()" & vbCrLf & "Attribute P" & N & ".UBE_CopyOf = ""12" & N & """" & vbCrLf & "    x = " & N Mod 4 & vbCrLf & "    y = 2" & vbCrLf & "End Sub" & vbCrLf
End Function

Private Sub Write1(ByVal Path As String, ByVal Text As String)
    Dim enc As Long
    enc = ENC_ANSI
    Check "written " & Path, SaveText(Path, Text, enc) = ""
End Sub

Private Function Read1(ByVal Path As String) As String
    Dim enc As Long
    Read1 = LoadText(Path, enc)
End Function

Private Sub Project(ByVal Lib As String, ByVal Folder As String)
    Dim p As ProjectDoc, missing As String, d As ModuleDoc, l As Long, took As String, s As String, text As String, f As String, k As Long, e As ModuleDoc, kind As String, top As Long, a As Long, c As Long, m As ModuleDoc
    f = JoinPath(Folder, "lib")
    Check "the library copied", CopyFolder(Lib, f) = ""
    Check "never over another", CopyFolder(Lib, f) <> ""
    Check "all of it", Read1(JoinPath(JoinPath(f, "win-lib"), "WinLib.ube")) = Read1(JoinPath(JoinPath(Lib, "win-lib"), "WinLib.ube"))
    Write1 JoinPath(Folder, "Used.ube"), "Type=Exe" & vbCrLf & "Module=UsedMain; UsedMain.bas" & vbCrLf & "Startup=""Sub Main""" & vbCrLf & "Name=""Used""" & vbCrLf & "Console=Yes" & vbCrLf
    Write1 JoinPath(Folder, "UsedMain.bas"), "Attribute VB_Name = ""UsedMain""" & vbCrLf & "Public Sub Main()" & vbCrLf & "    Console.Show" & vbCrLf & "    Console.WriteLine Left(""abcdef"", 2) & Right(""abcdef"", 2)" & vbCrLf & "End Sub" & vbCrLf
    Set p = New ProjectDoc
    Check "loaded", p.Load(JoinPath(Folder, "Used.ube"), missing) = "" And missing = ""
    p.PutSetting "Library", "lib", True
    Check "its library", FullPath("", LibraryOf(p)) = FullPath("", f)
    s = JoinPath(f, "Strings.bas")
    Check "name in the library", NameInLibrary(p, s) = "Strings.bas" And NameInLibrary(p, JoinPath(JoinPath(f, "win-lib"), "Desktop.bas")) = "win-lib/Desktop.bas"
    Check "not in it", NameInLibrary(p, p.Path) = ""
    text = Read1(s)
    ' where the caret is
    Set e = New ModuleDoc
    e.Path = s: e.Kind = "module": e.FromLibrary = True
    Check "opened", e.OpenText() = ""
    For k = 0 To e.Buffer.Count - 1
        If ProcStart(e.Buffer.Item(k), took) = "function" Then If took = "Left" Then Exit For
    Next
    Check "the procedure at the caret", ProcedureAt(e.Buffer, k + 1, kind, top) = "Left" And kind = "sub" And top = k
    Check "from its comment", Left$(e.Buffer.Item(k - 1), 1) <> "'" Or ProcedureAt(e.Buffer, k - 1, kind, top) = "Left"
    Check "none in the declarations", ProcedureAt(e.Buffer, 0, kind, top) = "" And top = -1
    took = ""
    ' the first copy
    Check "Left", TakeCopy(p, "Strings.bas", text, "Strings", "Left", "sub", d, l, took) = ""
    Check "its file", d.Path = JoinPath(Folder, "Strings.bas") And d.CopyOf = "Strings.bas" And d.IsNew And d.Kind = "module"
    Check "its line", InStr(d.Buffer.Item(l), "Function Left(") > 0
    Check "the project's line", InStr(p.FileText(), "LibraryCopy=Strings.bas; Strings.bas") > 0
    Check "what it needs", InStr(took, "Piece") > 0
    Check "no mark is seen", InStr(d.Buffer.Part(0, 0, d.Buffer.Count - 1, 0), "UBE_CopyOf") = 0 And InStr(d.FileText(), "Attribute Left.UBE_CopyOf") > 0
    Check "refused", TakeCopy(p, "Strings.bas", text, "Strings", "Len", "sub", m, k, s) <> ""
    Check "nothing newer", NewerIn(p) = ""
    ' a second one: marks stay
    d.Buffer.Mark(l + 1) = 2
    s = d.FileText()
    Check "Right", TakeCopy(p, "Strings.bas", text, "Strings", "Right", "sub", m, k, took) = "" And m Is d
    Check "both", InStr(d.Buffer.Item(k), "Function Right(") > 0 And InStr(d.Buffer.Item(LineOfPart(d, text, "sub", "Left")), "Function Left(") > 0
    Check "the breakpoint stays", d.Buffer.Mark(LineOfPart(d, text, "sub", "Left") + 1) = 2
    k = d.Buffer.Count
    Check "undone at once", d.Buffer.Undo(a, c) And d.FileText() = s
    d.Buffer.Redo a, c
    Check "again", d.Buffer.Count = k
    ' a change in the copy, then one in the library
    l = LineOfPart(d, text, "sub", "Left")
    d.Buffer.Change l + 1, 0, l + 1, 0, "    If Text = ""abcdef"" Then Left = ""<my>"": Exit Function" & vbCrLf
    Check "changed", Left$(RowOf(CompareCopy(text, d.FileText()), "sub", "Left"), 8) = "changed "
    Check "still not newer", NewerIn(p) = ""
    k = InStr(text, "Function Left(")
    k = InStr(InStr(k, text, "Left.UBE_ArgNames"), text, vbCrLf)
    Write1 JoinPath(f, "Strings.bas"), Left$(text, k + 1) & "    If Text = ""?"" Then Exit Function" & vbCrLf & Mid$(text, k + 2)
    Check "newer", NewerIn(p) = "sub Left" & vbTab & "Strings.bas" & vbLf
    text = OriginalText(d)
    PutText1 d, KeepCopy(text, d.FileText(), "Left", "sub")
    Check "kept", NewerIn(p) = "" And InStr(d.FileText(), "<my>") > 0
    d.Buffer.Undo a, c
    Check "undone: newer", NewerIn(p) <> ""
    d.Buffer.Redo a, c
    ' another name
    l = LineOfPart(d, text, "sub", "Right")
    s = d.FileText()
    k = InStr(d.Buffer.Item(l), "Right(")
    d.Buffer.Change l, k - 1, l, k + 4, "Tail"
    Check "renamed: a new one", InStr(d.FileText(), "Right.UBE_CopyOf") = 0 And InStr(d.FileText(), "Tail.UBE_CopyOf") = 0 And Left$(RowOf(CompareCopy(text, d.FileText()), "sub", "Tail"), 4) = "new "
    Check "lines still right", InStr(d.Buffer.Item(LineOfPart(d, text, "sub", "Tail")), "Function Tail(") > 0 And InStr(d.Buffer.Item(LineOfPart(d, text, "sub", "Left")), "Function Left(") > 0
    d.Buffer.Undo a, c
    Check "undone: the copy", d.FileText() = s
    ' the library's own again
    DropCopy d, "sub", "Right"
    Check "dropped", RowOf(CompareCopy(text, d.FileText()), "sub", "Right") = "" And RowOf(CompareCopy(text, d.FileText()), "sub", "Left") <> ""
    d.Buffer.Undo a, c
    Check "undone: there", d.FileText() = s
    d.Buffer.Redo a, c
    ' into a module of the project
    Set m = p.Docs(1)
    Check "module opened", m.OpenText() = ""
    m.Buffer.Change m.Buffer.Count - 1, 0, m.Buffer.Count - 1, 0, d.Buffer.FullPart(LineOfPart(d, text, "sub", "Left"), 0, d.Buffer.Count - 1, 0)
    Check "pasted without its mark", InStr(m.Buffer.Whole(), "<my>") > 0 And InStr(m.FileText(), "UBE_CopyOf") = 0
    m.Buffer.Undo a, c
    ' saved, and read again
    Check "saved", d.Save() = "" And p.Save() = ""
    Set p = New ProjectDoc
    Check "read again", p.Load(JoinPath(Folder, "Used.ube"), missing) = "" And p.Docs.Count = 2
    Check "the copy", p.Docs(2).CopyOf = "Strings.bas" And p.Docs(2).Name = "Strings" And p.Docs(2).Kind = "module"
    p.DocMoved p.Docs(2), "Strings", JoinPath(Folder, "Other.bas"), True
    Check "moved", InStr(p.FileText(), "LibraryCopy=Strings.bas; Other.bas") > 0
    p.RemoveDoc p.Docs(2)
    Check "removed", InStr(p.FileText(), "LibraryCopy") = 0 And p.Docs.Count = 1
End Sub

' In a .vbp the line stands in the section [UBE]; a class of the library, and a file name that is taken.
Private Sub OldProject(ByVal Lib As String, ByVal Folder As String)
    Dim p As ProjectDoc, missing As String, d As ModuleDoc, l As Long, took As String
    Write1 JoinPath(Folder, "Old.vbp"), "Type=Exe" & vbCrLf & "Module=UsedMain; UsedMain.bas" & vbCrLf & "Startup=""Sub Main""" & vbCrLf & "Name=""Old""" & vbCrLf
    Set p = New ProjectDoc
    Check "old project", p.Load(JoinPath(Folder, "Old.vbp"), missing) = ""
    p.PutSetting "Library", "lib", True
    Check "a member", TakeCopy(p, "Collection.cls", Read1(JoinPath(Lib, "Collection.cls")), "Collection", "Count", "sub", d, l, took) = ""
    Check "a class", d.Kind = "class" And InStr(d.Buffer.Item(l), "Function Count(") > 0
    Check "[UBE]", InStr(p.FileText(), "[UBE]" & vbCrLf & "Library=""lib""" & vbCrLf & "LibraryCopy=Collection.cls; Collection.cls") > 0
    Check "taken", TakeCopy(p, "Strings.bas", Read1(JoinPath(Lib, "Strings.bas")), "Strings", "Left", "sub", d, l, took) = "" And FilePart(d.Path) = "StringsCopy.bas"
End Sub
