Attribute VB_Name = "OwnCopies"
' The project's own copies of procedures of the library (ide/DESIGN.md "Changing the library"): what the windows need of it, without a window.
' compiler/LibraryCopies.bas knows what such a file has in it.
Option Explicit

' The folder of the library that Project uses.
Public Function LibraryOf(ByVal Project As ProjectDoc) As String
    Dim s As String
    If Not Project Is Nothing Then s = Project.Setting("Library")
    If s = "" Then LibraryOf = LibraryFolder() Else LibraryOf = FullPath(Project.Folder, s)
End Function

' How LibraryCopy= names the library's file Path: Strings.bas, win-lib/Desktop.bas. "": it is no file of the project's library.
Public Function NameInLibrary(ByVal Project As ProjectDoc, ByVal Path As String) As String
    Dim root As String
    root = FullPath("", LibraryOf(Project))
    Path = FullPath("", Path)
    If root = "" Then Exit Function
    If Right$(root, 1) <> PathSeparator() Then root = root & PathSeparator()
    If FileKey(Left$(Path, Len(root))) = FileKey(root) Then NameInLibrary = Replace(Mid$(Path, Len(root) + 1), "\", "/")
End Function

' The library's file that the copy file Doc has procedures of.
Public Function OriginalOf(ByVal Doc As ModuleDoc) As String
    OriginalOf = FullPath(LibraryOf(Doc.Project), Replace(Doc.CopyOf, "/", PathSeparator()))
End Function

Public Function CopyDocOf(ByVal Project As ProjectDoc, ByVal File As String) As ModuleDoc
    Dim d As ModuleDoc
    For Each d In Project.Docs
        If d.CopyOf <> "" And LCase$(d.CopyOf) = LCase$(File) Then Set CopyDocOf = d: Exit Function
    Next
End Function

' The procedure at line L, or the one that a comment in line L stands above. Kind: sub, get, let or set. Top: its first line; -1 and "": there is none.
Public Function ProcedureAt(ByVal Buffer As TextBuffer, ByVal L As Long, ByRef Kind As String, ByRef Top As Long) As String
    Dim k As Long, s As String
    Top = -1: Kind = ""
    For k = L To 0 Step -1
        If k < L Then If IsProcEnd(Buffer.Item(k)) Then Exit For
        s = ProcStart(Buffer.Item(k), ProcedureAt)
        If s <> "" Then Top = k: Exit For
    Next
    If Top < 0 Then
        For k = L To Buffer.Count - 1
            s = ProcStart(Buffer.Item(k), ProcedureAt)
            If s <> "" Then Top = k: Exit For
            If Left$(LTrim$(Buffer.Item(k)), 1) <> "'" Then Exit For
        Next
    End If
    If Top < 0 Then ProcedureAt = "": Exit Function
    If Left$(s, 8) = "property" Then Kind = Mid$(s, 10) Else Kind = "sub"
End Function

' Puts the library's procedure Name into the project's copy file for File (NameInLibrary), with what it needs; the file is made when there is none.
' "" or why not. Doc: the copy file; L: the line of the procedure there; Took: what came with it, a line "kind name" for each.
Public Function TakeCopy(ByVal Project As ProjectDoc, ByVal File As String, ByVal LibText As String, ByVal Module As String, ByVal Name As String, ByVal Kind As String, _
    ByRef Doc As ModuleDoc, ByRef L As Long, ByRef Took As String) As String
    Dim text As String, was As String, path As String, n As Long, w() As String, k As Long
    TakeCopy = CopyRefusal(Module, Name)
    If TakeCopy <> "" Then Exit Function
    Set Doc = CopyDocOf(Project, File)
    If Not Doc Is Nothing Then
        TakeCopy = Doc.OpenText()
        If TakeCopy <> "" Then Exit Function
        was = Doc.FileText()
    End If
    text = CopyFileText(LibText, was, File, Module, Name, Kind)
    If text = was Then
        If was = "" Then TakeCopy = "The library's file has no procedure " & Name & ".": Exit Function
    ElseIf Doc Is Nothing Then
        ' the name that the library's file has, unless there is such a file already
        path = JoinPath(Project.Folder, FilePart(Replace(File, "/", PathSeparator())))
        Do While IsTaken(Project, path)
            n = n + 1
            path = JoinPath(Project.Folder, BaseName(FilePart(Replace(File, "/", PathSeparator()))) & "Copy" & IIf(n > 1, CStr(n), "") & "." & Extension(File))
        Loop
        Set Doc = New ModuleDoc
        Doc.Kind = IIf(Extension(File) = "cls", "class", "module")
        Doc.CopyOf = File
        Doc.Name = Module
        Doc.Path = path
        Doc.IsNew = True
        Doc.TakeText text, ENC_ANSI
        Project.AddDoc Doc
    Else
        PutText1 Doc, text
    End If
    w = Split(CopyNeeds(LibText, Module, Name, Kind), vbLf)
    For k = 0 To UBound(w)
        If w(k) <> "" And LCase$(w(k)) <> LCase$(Kind & " " & Name) Then Took = Took & w(k) & vbLf
    Next
    L = LineOfPart(Doc, LibText, Kind, Name)
End Function

Private Function IsTaken(ByVal Project As ProjectDoc, ByVal Path As String) As Boolean
    Dim d As ModuleDoc
    If FileExists(Path) Then IsTaken = True: Exit Function
    For Each d In Project.Docs
        If FileKey(d.Path) = FileKey(Path) Then IsTaken = True: Exit Function
    Next
End Function

' The row of CompareCopy for the procedure Name of the copy file, "" when it does not have it.
Public Function RowOf(ByVal Rows As String, ByVal Kind As String, ByVal Name As String) As String
    Dim w() As String, k As Long, v() As String
    w = Split(Rows, vbLf)
    For k = 0 To UBound(w)
        v = Split(w(k) & "  ", " ")
        If v(1) = Kind And LCase$(v(2)) = LCase$(Name) Then RowOf = w(k): Exit Function
    Next
End Function

' The line of a procedure in the copy file as the editor counts it, -1: it is not there.
Public Function LineOfPart(ByVal Doc As ModuleDoc, ByVal LibText As String, ByVal Kind As String, ByVal Name As String) As Long
    Dim s As String
    LineOfPart = -1
    s = RowOf(CompareCopy(LibText, Doc.FileText()), Kind, Name)
    If s <> "" Then LineOfPart = Doc.Buffer.LineAt(Val(Split(s, " ")(3)))
End Function

' The text of the library's file that the copy file Doc belongs to, "" when it is not there. What the IDE has open counts (Work.DocAt), else the file.
Public Function OriginalText(ByVal Doc As ModuleDoc) As String
    Dim enc As Long, f As String
    f = OriginalOf(Doc)
    If FileExists(f) Then OriginalText = LoadText(f, enc)
End Function

' The copies of Project whose original in the library is another one now: a line "kind name" and the file for each, with a Tab between.
Public Function NewerIn(ByVal Project As ProjectDoc) As String
    Dim d As ModuleDoc, w() As String, k As Long, v() As String, t As String
    For Each d In Project.Docs
        If d.CopyOf <> "" Then
            If d.OpenText() = "" Then
                t = OriginalText(d)
                If t <> "" Then
                    w = Split(CompareCopy(t, d.FileText()), vbLf)
                    For k = 0 To UBound(w)
                        If Right$(w(k), 6) = " newer" Then v = Split(w(k), " "): If v(0) = "changed" Then NewerIn = NewerIn & v(1) & " " & v(2) & vbTab & d.CopyOf & vbLf
                    Next
                End If
            End If
        End If
    Next
End Function

' Takes a procedure out of the copy file: the library's own counts again.
Public Sub DropCopy(ByVal Doc As ModuleDoc, ByVal Kind As String, ByVal Name As String)
    Dim c As SourceParts, i As Long, a As Long, b As Long
    Set c = New SourceParts
    c.Read Doc.FileText()
    i = c.Find(LCase$(Name), Kind)
    If i < 0 Then Exit Sub
    a = Doc.Buffer.LineAt(c.FirstLine(i) + 1): b = Doc.Buffer.LineAt(c.LastLine(i) + 1)
    If a > 0 Then If Trim$(Doc.Buffer.Item(a - 1)) = "" Then a = a - 1
    If b < Doc.Buffer.Count - 1 Then
        Doc.Buffer.Change a, 0, b + 1, 0, ""
    ElseIf a > 0 Then
        Doc.Buffer.Change a - 1, Len(Doc.Buffer.Item(a - 1)), b, Len(Doc.Buffer.Item(b)), ""
    Else
        Doc.Buffer.Change 0, 0, b, Len(Doc.Buffer.Item(b)), ""
    End If
End Sub

' Doc gets the text NewText (the whole file): one step for Undo, which touches only the lines that differ, so bookmarks and breakpoints stay.
Public Sub PutText1(ByVal Doc As ModuleDoc, ByVal NewText As String)
    Dim a() As String, b() As String, h() As Long, n As Long, k As Long, j As Long, size As Long, t As String, buf As TextBuffer, l1 As Long, c1 As Long, l2 As Long, c2 As Long, more As Boolean
    Set buf = Doc.Buffer
    size = HeadSize(NewText, k)
    a = Split(Replace(buf.Whole(), vbCrLf, vbLf), vbLf)
    b = Split(Replace(Mid$(NewText, size + 1), vbCrLf, vbLf), vbLf)
    n = Hunks(a, b, h)
    ' a hidden line goes with the line that it hangs on; then hunks that touch each other are one
    For k = 0 To n - 1
        Do
            more = False
            If h(k, 0) <= UBound(a) Then If NoteName(a(h(k, 0))) <> "" Then more = True
            If h(k, 2) <= UBound(b) Then If NoteName(b(h(k, 2))) <> "" Then more = True
            If Not more Or h(k, 0) = 0 Or h(k, 2) = 0 Then Exit Do
            h(k, 0) = h(k, 0) - 1: h(k, 2) = h(k, 2) - 1
        Loop
        Do While h(k, 1) <= UBound(a)
            If NoteName(a(h(k, 1))) = "" Then Exit Do
            h(k, 1) = h(k, 1) + 1: h(k, 3) = h(k, 3) + 1
        Loop
    Next
    For k = n - 1 To 1 Step -1
        If h(k, 0) <= h(k - 1, 1) Then h(k - 1, 1) = h(k, 1): h(k - 1, 3) = h(k, 3): h(k, 0) = -1
    Next
    buf.BeginGroup
    For k = n - 1 To 0 Step -1
        If h(k, 0) >= 0 Then
            t = ""
            For j = h(k, 2) To h(k, 3) - 1
                t = t & b(j) & vbCrLf
            Next
            If h(k, 0) <= UBound(a) Then
                l1 = buf.LineAt(buf.HeadLines + h(k, 0) + 1): c1 = 0
            Else
                l1 = buf.Count - 1: c1 = Len(buf.Item(l1)): t = vbCrLf & t
            End If
            If h(k, 1) <= UBound(a) Then
                l2 = buf.LineAt(buf.HeadLines + h(k, 1) + 1): c2 = 0
            Else
                l2 = buf.Count - 1: c2 = Len(buf.Item(l2))
                If Right$(t, 2) = vbCrLf Then t = Left$(t, Len(t) - 2) Else If t = "" And l1 > 0 And c1 = 0 Then l1 = l1 - 1: c1 = Len(buf.Item(l1))
            End If
            buf.Change l1, c1, l2, c2, t
        End If
    Next
    buf.EndGroup
End Sub

' Where two texts differ: H(k, 0 to 3) are lines of A (first, and the one after the last) and of B. The number of such places, in their order.
Public Function Hunks(A() As String, B() As String, H() As Long) As Long
    Dim top As Long, na As Long, nb As Long, i As Long, j As Long, c() As Long, wide As Long, inIt As Boolean
    ReDim H(0 To 63, 0 To 3)
    na = UBound(A) + 1: nb = UBound(B) + 1
    Do While top < na And top < nb
        If A(top) <> B(top) Then Exit Do
        top = top + 1
    Loop
    Do While na > top And nb > top
        If A(na - 1) <> B(nb - 1) Then Exit Do
        na = na - 1: nb = nb - 1
    Loop
    If na = top And nb = top Then Exit Function
    If na = top Or nb = top Or CDbl(na - top) * (nb - top) > 4000000# Then
        H(0, 0) = top: H(0, 1) = na: H(0, 2) = top: H(0, 3) = nb
        Hunks = 1
        Exit Function
    End If
    ' c: how many lines the rests from (i, j) have in common at most
    wide = nb - top + 1
    ReDim c(0 To (na - top + 1) * wide - 1)
    For i = na - top - 1 To 0 Step -1
        For j = nb - top - 1 To 0 Step -1
            If A(top + i) = B(top + j) Then
                c(i * wide + j) = c((i + 1) * wide + j + 1) + 1
            ElseIf c((i + 1) * wide + j) >= c(i * wide + j + 1) Then
                c(i * wide + j) = c((i + 1) * wide + j)
            Else
                c(i * wide + j) = c(i * wide + j + 1)
            End If
        Next
    Next
    Dim t() As Long, k As Long, m As Long
    ReDim t(0 To na + nb, 0 To 3)
    i = 0: j = 0
    Do While i < na - top Or j < nb - top
        inIt = True
        If i < na - top And j < nb - top Then If A(top + i) = B(top + j) Then inIt = False
        If Not inIt Then
            i = i + 1: j = j + 1
            If k > m Then m = k
        Else
            If k = m Then t(k, 0) = top + i: t(k, 2) = top + j: k = k + 1
            If j >= nb - top Then
                i = i + 1
            ElseIf i >= na - top Then
                j = j + 1
            ElseIf c((i + 1) * wide + j) >= c(i * wide + j + 1) Then
                i = i + 1
            Else
                j = j + 1
            End If
            t(k - 1, 1) = top + i: t(k - 1, 3) = top + j
        End If
    Loop
    ReDim H(0 To k, 0 To 3)
    For i = 0 To k - 1
        For j = 0 To 3: H(i, j) = t(i, j): Next
    Next
    Hunks = k
End Function

' A copy of the folder From with all in it; ToFolder must not be there yet. "" or what went wrong.
Public Function CopyFolder(ByVal From As String, ByVal ToFolder As String) As String
    Dim list As Collection, folders As Collection, s As String, v As Variant
    If FolderExists(ToFolder) Or FileExists(ToFolder) Then CopyFolder = ToFolder & " is there already.": Exit Function
    On Error GoTo Failed
    MkDir ToFolder
    Set list = New Collection: Set folders = New Collection
    s = Dir$(JoinPath(From, "*"), vbDirectory)
    Do While s <> ""
        If s <> "." And s <> ".." Then If FolderExists(JoinPath(From, s)) Then folders.Add s Else list.Add s
        s = Dir$()
    Loop
    For Each v In list
        FileCopy JoinPath(From, v), JoinPath(ToFolder, v)
    Next
    For Each v In folders
        CopyFolder = CopyFolder(JoinPath(From, v), JoinPath(ToFolder, v))
        If CopyFolder <> "" Then Exit Function
    Next
    Exit Function
Failed:
    CopyFolder = ToFolder & ": " & Err.Description
End Function

' The project file that lists the library's file Path: the .ube beside it.
Public Function LibraryProject(ByVal Path As String) As String
    Dim s As String
    s = Dir$(JoinPath(FolderPart(Path), "*.ube"))
    If s <> "" Then LibraryProject = JoinPath(FolderPart(Path), s)
End Function
