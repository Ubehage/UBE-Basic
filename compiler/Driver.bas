Attribute VB_Name = "Driver"
' The compiler's start: reads the command line and the project, compiles every module, and runs LLVM's
' tools to make the program.
'
'   ubec <project.ube | project.vbp | module.bas> <output> [-target windows|linux] [-d A=1:B=2] [-library folder] [-debug] [-check] [-keep]
'   ubec <project or module> <output> -bare [-address 0x100000]     a program without an operating system (DESIGN.md "Programs without an operating system")
'
' A project's own ExeName32= names the output when it is left out.
' Without -target the program is made for the system the compiler runs on.
'
' Exit codes: 0 the program was made; 1 the source has errors; 2 a wrong command line or a tool failed.
'
' The UBE builds parse, generate and run clang on several threads (vb6-lang/03-threads.md "The compiler"):
' the jobs of each stage are numbered, workers take the next number until none is left, and every result
' goes to the job's own place. The seed (UBE = 0) does the same jobs in order. Results are taken in job
' order, so both give the same files and messages.
Option Explicit

Private Const JOB_PARSE As Long = 1
Private Const JOB_WORK As Long = 2
Private Const JOB_FINISH As Long = 4
Private Const JOB_TOOL As Long = 3
Private Const MAX_WORKERS As Long = 16

' What the jobs of a stage work on (set before the stage, read by the jobs; each job writes only its own
' elements).
Private mLibRoot As String         ' the folder of the standard library,
Private mLibFrom As String         ' who named it: " (named by ...)", "" for the compiler's own
Private mWork As String            ' the folder for the intermediate files, once it is made,
Private mKeep As Boolean           ' and whether it stays
Private mProj As ProjectFile
Private mLibConsts As CondTable
Private mUserConsts As CondTable
Private mUsed As ComTypes          ' the type libraries of the program
Private mFar As String             ' "|Library.Class|...": the ActiveX controls on its forms
Private mComp As Compilation
Private mMods() As SourceModule
Private mCopyText() As String           ' the text of a module of the library with the project's copies, where they start, their new names, their file (TakeCopies)
Private mCopyAt() As Long
Private mCopyNames() As String
Private mCopyFile() As String
Private mOwnCallNew As Boolean     ' CallNew is a procedure of the program in the modules that ParseOne reads now
Private mDiags() As Diagnostics
Private mLlFiles() As String
Private mImports() As String
Private mGens() As CodeGen
Private mJobMods() As Long              ' the module of each job of JOB_WORK and JOB_FINISH
Private mToolCmd() As String
Private mToolRc() As Long
Private mToolFile() As String         ' the file that command makes an object file of; "" for another tool
Private mNextJob As Long
Private mJobCount As Long
' What the IDE needs (ide/DESIGN.md): texts in place of files, a check without LLVM's tools, messages kept instead of written
Private mOverPath() As String
Private mOverText() As String
Private mOverCount As Long
Private mInPath() As String               ' files with bytes (.frx) that are read from another place
Private mInOther() As String
Private mInCount As Long
Private mCheck As Boolean
Private mQuiet As Boolean
Private mSaid As String
Private mOwnLib As Boolean            ' a check of std-lib's own project (LibraryOf)
Private mSets() As String, mSetCount As Long      ' the options -set
Private mLive As Boolean              ' the program shows its controls to the IDE's designer (std-lib's Lives.bas)
Private mBare As Boolean              ' the program that is made has no operating system
Private mLog As String                ' the file for the messages, "": the console
Private mMostWorkers As Long          ' 0: MAX_WORKERS
Private mLocks As Boolean             ' -locks: see DESIGN.md "The library's locks are leaves"
Private mEdit As String               ' -edit: the folder with what a change of the running program needs,
Private mPatch As String              ' and -patch: the addresses in it; "": the program itself is made
Private mMoved As String              ' and -moved: what its file has, with the paths as PathKey gives them
Private mPaths As String              ' for -edit: the project and its library, as they are written into the program
Private mDeclares As String           ' and its declarations (ChangeJudge)
Private mLibraryTo As String          ' DescribeComponent: only the type library is wanted, in this file; "": it is written
Private mParts As String              ' -parts: the components of the program that lie elsewhere for now. Each line: the name of the file that programs know, a tab,
                                      ' the file, a tab, the project it is made from

' Exit codes: 0 made; 1 errors in the program compiled; 2 a bad command line or setup; 3 an error in the
' compiler itself, printed instead of a message box (it would hang the run); 4 the running program cannot be changed so.
#If IDE = 0 Then
Public Sub Main()
    RunCommand CommandText()
End Sub
#End If

' Does what a command line asks for and ends the process.
Public Sub RunCommand(ByVal Line As String)
    Dim args() As String, argCount As Long, i As Long, a As String
    Dim inputPath As String, outputPath As String, keep As Boolean, linux As Boolean, defines As String
    Dim started As Long, code As Long, debugging As Boolean, whole As Boolean, library As String, bare As Boolean, address As String, target As Boolean
    Dim reader As ProjectFile, movedRows() As String, k As Long
    On Error GoTo Crashed
    started = Milliseconds()
    linux = (PathSeparator() = "/")      ' the system the compiler runs on, unless -target says otherwise
    argCount = SplitArgs(Line, args)
    For i = 0 To argCount - 1
        a = args(i)
        If LCase$(a) = "-keep" Then
            keep = True
        ElseIf LCase$(a) = "-debug" Then
            debugging = True
        ElseIf LCase$(a) = "-whole" Then
            whole = True        ' (for work on std-lib: all of it is made, so that its errors show)
        ElseIf LCase$(a) = "-check" Then
            mCheck = True       ' (only the errors)
        ElseIf LCase$(a) = "-live" Then
            mLive = True        ' (from the IDE: instead of the program, its controls for the designer)
        ElseIf LCase$(a) = "-texts" Then
            ' (from the IDE: modules that are not saved. Each line: the module's path, a tab, the file with its text)
            i = i + 1
            If i >= argCount Then Usage "-texts needs a file": Exit Sub
            TakeTexts args(i)
        ElseIf LCase$(a) = "-parts" Then
            ' (from the IDE: the components of the group that run with the program)
            i = i + 1
            If i >= argCount Then Usage "-parts needs a file": Exit Sub
            PutParts Replace(ReadTextFile(args(i)), vbCr, "")
        ElseIf LCase$(a) = "-log" Then
            ' (from the IDE: the messages go to this file, which is opened and closed for each)
            i = i + 1
            If i >= argCount Then Usage "-log needs a file": Exit Sub
            mLog = args(i)
#If UBE Then
        ElseIf LCase$(a) = "-locks" Then
            ' (for tests of std-lib: the program ends loudly when anything but plain memory is used under one of the library's locks)
            mLocks = True
        ElseIf LCase$(a) = "-edit" Then
            ' (from the IDE: a debug build whose code can be changed while it runs. The folder is for this program alone)
            i = i + 1
            If i >= argCount Then Usage "-edit needs a folder": Exit Sub
            mEdit = args(i)
            If Right$(mEdit, 1) = PathSeparator() Then mEdit = Left$(mEdit, Len(mEdit) - 1)
            debugging = True
        ElseIf LCase$(a) = "-patch" Then
            ' (what has changed since then, for the program that runs: the addresses that it told, with a comma between)
            i = i + 1
            If i >= argCount Then Usage "-patch needs the program's addresses": Exit Sub
            mPatch = args(i)
        ElseIf LCase$(a) = "-moved" Then
            ' (for -patch: how the lines of the changed files moved, so that a procedure that is running can go on. Each line: the module's path, a tab,
            ' and "from-to>new ...": lines from to to are now at new and after it; those that are not in it are gone. An open end is 0)
            i = i + 1
            If i >= argCount Then Usage "-moved needs a file": Exit Sub
            movedRows = Split(Replace(ReadTextFile(args(i)), vbCr, ""), vbLf)
            For k = 0 To UBound(movedRows)
                If InStr(movedRows(k), vbTab) > 0 Then mMoved = mMoved & PathKey(Left$(movedRows(k), InStr(movedRows(k), vbTab) - 1)) & Mid$(movedRows(k), InStr(movedRows(k), vbTab)) & vbLf
            Next
            If mMoved = "" Then mMoved = vbLf
#End If
        ElseIf LCase$(a) = "-d" Then
            i = i + 1
            If i >= argCount Then Usage "-d needs compiler constants, for example -d DEBUG=1:TRACE=-1": Exit Sub
            If defines <> "" Then defines = defines & ":"
            defines = defines & args(i)
        ElseIf LCase$(a) = "-set" Then
            i = i + 1
            If i >= argCount Then Usage "-set needs a line of a project file, for example -set VisualStyles=0": Exit Sub
            If InStr(args(i), "=") < 2 Then Usage "-set takes Name=Value, not " & args(i): Exit Sub
            ReDim Preserve mSets(0 To mSetCount)
            mSets(mSetCount) = args(i)
            mSetCount = mSetCount + 1
        ElseIf LCase$(a) = "-library" Then
            i = i + 1
            If i >= argCount Then Usage "-library needs the folder of a standard library": Exit Sub
            library = args(i)
            If Trim$(library) = "" Then Usage "-library needs the folder of a standard library": Exit Sub
        ElseIf LCase$(a) = "-bare" Then
            bare = True         ' (a program without an operating system)
        ElseIf LCase$(a) = "-address" Then
            i = i + 1
            If i >= argCount Then Usage "-address needs the address a raw file is made for, for example 0x100000": Exit Sub
            Set reader = New ProjectFile
            address = reader.LinkAddress(args(i))
            If address = "" Then Usage ADDRESS_RULE & ", not " & args(i): Exit Sub
        ElseIf LCase$(a) = "-target" Then
            target = True
            i = i + 1
            If i >= argCount Then Usage "-target needs windows or linux": Exit Sub
            Select Case LCase$(args(i))
            Case "windows": linux = False
            Case "linux": linux = True
            Case Else: Usage "unknown target " & args(i): Exit Sub
            End Select
        ElseIf Left$(a, 1) = "-" Then
            Usage "unknown option " & a: Exit Sub
        ElseIf inputPath = "" Then
            inputPath = a
        ElseIf outputPath = "" Then
            outputPath = a
        Else
            Usage "too many file names": Exit Sub
        End If
    Next
    If inputPath = "" Then Usage "": Exit Sub
    If mPatch <> "" And mEdit = "" Then Usage "-patch goes with -edit": Exit Sub
#If UBE Then
    If mEdit <> "" Then OneSpelling inputPath, library
#End If
    code = Compile(inputPath, outputPath, linux, keep, defines, debugging, whole, library, bare, address, target)
    If code = 0 And Not mCheck And mPatch = "" Then Say "ubec: made " & outputPath & " in " & Seconds(Milliseconds() - started) & " s"
    EndProcess code
    Exit Sub
Crashed:
    If Err.Number = ERR_LIBRARY Then
        Say LibraryLacks(Err.Description)
        If mWork <> "" And Not mKeep Then RemoveFolder mWork
        EndProcess 2
    End If
    Say InternalError(Err.Number, Err.Description)
    EndProcess 3
End Sub

Private Function InternalError(ByVal Number As Long, ByVal What As String) As String
    InternalError = "ubec: internal error " & Number & ": " & What & " (please report it"
    If mLibFrom <> "" Then InternalError = InternalError & "; the standard library in " & mLibRoot & mLibFrom & " may not fit this compiler"
    InternalError = InternalError & ")"
End Function

Private Function LibraryLacks(ByVal What As String) As String
    LibraryLacks = "ubec: error: the standard library in " & mLibRoot & mLibFrom & " has no " & What & _
        ", which this compiler needs: it may be the library of another version of UBE-Basic"
End Function

Private Sub Usage(ByVal Problem As String)
    If Problem <> "" Then Say "ubec: error: " & Problem
    Say "usage: ubec <project.ube | project.vbp | module.bas> [output] [-target windows|linux] [-d A=1:B=2] [-library folder] [-set Name=Value] [-debug] [-keep]"
    Say "       ubec <project or module> <output, .efi for a UEFI program> -bare [-address 0x100000] [-d A=1:B=2] [-keep]"
    EndProcess 2
End Sub

' A message: to the output, or kept for Analyse.
Private Sub Say(ByVal Text As String)
    Dim f As Integer
    If mQuiet Then
        mSaid = mSaid & Text & vbLf
    ElseIf mLog = "" Then
        WriteLine Text
    Else
        f = FreeFile
        Open mLog For Append As #f
        Print #f, Text
        Close #f
    End If
End Sub

Private Sub TakeTexts(ByVal Path As String)
    Dim lines() As String, k As Long, p As Long
    lines = Split(ReadTextFile(Path), vbLf)
    For k = 0 To UBound(lines)
        p = InStr(lines(k), vbTab)
        If Right$(lines(k), 6) = vbTab & "bytes" Then
            PutFile Left$(lines(k), p - 1), Mid$(lines(k), p + 1, Len(lines(k)) - p - 6)
        ElseIf p > 0 Then
            PutText Left$(lines(k), p - 1), ReadTextFile(Mid$(lines(k), p + 1))
        End If
    Next
End Sub

' From now on the file Path, that a form keeps its pictures and lists in, is read from Other.
Public Sub PutFile(ByVal Path As String, ByVal Other As String)
    If mInCount = 0 Then
        ReDim mInPath(0 To 7): ReDim mInOther(0 To 7)
    ElseIf mInCount > UBound(mInPath) Then
        ReDim Preserve mInPath(0 To 2 * mInCount): ReDim Preserve mInOther(0 To 2 * mInCount)
    End If
    mInPath(mInCount) = PathKey(Path)
    mInOther(mInCount) = Other
    mInCount = mInCount + 1
End Sub

' Where the file Path is read from.
Public Function PieceAt(ByVal Path As String) As String
    Dim k As Long, key As String
    If mInCount > 0 Then key = PathKey(Path)
    For k = 0 To mInCount - 1
        If mInPath(k) = key Then PieceAt = mInOther(k): Exit Function
    Next
    PieceAt = Path
End Function

' Path from the root, with the system's separators, without . and ..
Private Function OnePath(ByVal Path As String) As String
    Dim w() As String, k As Long, n As Long, sep As String
    sep = PathSeparator()
    If sep = "\" Then Path = Replace(Path, "/", "\") Else If Left$(Path, 1) <> "/" Then Path = Replace(Path, "\", "/")
    If Left$(Path, 2) = "\\" Then OnePath = Path: Exit Function
    If Left$(Path, 1) = sep Then
        If sep = "\" Then Path = Left$(CurDir$, 2) & Path
    ElseIf Mid$(Path, 2, 1) <> ":" Then
        Path = CurDir$ & sep & Path
    End If
    w = Split(Path, sep)
    n = 1
    For k = 1 To UBound(w)
        If w(k) = ".." Then
            If n > 1 Then n = n - 1
        ElseIf w(k) <> "." And w(k) <> "" Then
            w(n) = w(k): n = n + 1
        End If
    Next
    OnePath = w(0)
    For k = 1 To n - 1
        OnePath = OnePath & sep & w(k)
    Next
End Function

' For comparing: the same text for each way to write the same path.
Public Function PathKey(ByVal Path As String) As String
    PathKey = OnePath(Path)
    If PathSeparator() = "\" Then PathKey = LCase$(PathKey)
End Function

' From now on the file Path has the text Text for the compiler.
Public Sub PutText(ByVal Path As String, ByVal Text As String)
    If mOverCount = 0 Then
        ReDim mOverPath(0 To 15): ReDim mOverText(0 To 15)
    ElseIf mOverCount > UBound(mOverPath) Then
        ReDim Preserve mOverPath(0 To 2 * mOverCount): ReDim Preserve mOverText(0 To 2 * mOverCount)
    End If
    mOverPath(mOverCount) = PathKey(Path)
    mOverText(mOverCount) = Text
    mOverCount = mOverCount + 1
End Sub

Public Sub PutParts(ByVal Rows As String)
    mParts = Rows
End Sub

Public Sub ForgetTexts()
    mOverCount = 0: mInCount = 0
End Sub

Public Function SourceThere(ByVal Path As String) As Boolean
    Dim k As Long, key As String
    If mOverCount > 0 Then key = PathKey(Path)
    For k = 0 To mOverCount - 1
        If mOverPath(k) = key Then SourceThere = True: Exit Function
    Next
    SourceThere = FileExists(Path)
End Function

' The text of a source file: the one that PutText gave, else what the file has.
Public Function SourceText(ByVal Path As String) As String
    Dim k As Long, key As String
    If mOverCount > 0 Then key = PathKey(Path)
    For k = 0 To mOverCount - 1
        If mOverPath(k) = key Then SourceText = mOverText(k): Exit Function
    Next
    SourceText = ReadTextFile(Path)
End Function

' The errors and warnings of the project InputPath, a line for each, and in Found what its names mean (Nothing when it could not be read so
' far). Nothing is made. One call at a time: the state is this module's.
Public Function Analyse(ByVal InputPath As String, ByVal Linux As Boolean, ByVal Workers As Long, ByRef Found As Compilation) As String
    Dim code As Long, noOutput As String
    On Error GoTo Crashed
    mQuiet = True
    mCheck = True
    mMostWorkers = Workers
    mSaid = ""
    Set mComp = Nothing
    noOutput = "check"
    code = Compile(InputPath, noOutput, Linux, False, "", False, False, "", False, "", False)
    Set Found = mComp
    Analyse = mSaid
    LetGo
    Exit Function
Crashed:
    Set Found = Nothing
    If Err.Number = ERR_LIBRARY Then
        Analyse = mSaid & LibraryLacks(Err.Description) & vbLf
    Else
        Analyse = mSaid & InternalError(Err.Number, Err.Description) & vbLf
    End If
    LetGo
End Function

' Writes the type library of the component InputPath, as it would be made now, into the file File: what others see of it. False: the project has mistakes.
Public Function DescribeComponent(ByVal InputPath As String, ByVal Linux As Boolean, ByVal Workers As Long, ByVal File As String) As Boolean
    Dim found As Compilation, said As String
    mLibraryTo = File
    said = Analyse(InputPath, Linux, Workers, found)
    DescribeComponent = (mLibraryTo = "")
    mLibraryTo = ""
End Function

Private Sub LetGo()
    Dim k As Long
    On Error Resume Next                       ' (the array may have nothing yet)
    For k = 0 To UBound(mGens)
        If Not mGens(k) Is Nothing Then mGens(k).LetGo
    Next
    On Error GoTo 0
    Set mComp = Nothing
    Set mProj = Nothing
    Set mUsed = Nothing
    Set mLibConsts = Nothing
    Set mUserConsts = Nothing
    Erase mMods
    Erase mGens
    Erase mDiags
End Sub

' A check looks at the program's own modules only: std-lib's are taken as done. What is left of Count.
Private Function OwnJobs(ByVal Comp As Compilation, ByVal Count As Long) As Long
    Dim k As Long
    For k = 0 To Count - 1
        If Comp.Module(mJobMods(k)).IsLibrary And Comp.Module(mJobMods(k)).CopyAt = 0 And Not mOwnLib Then
            Comp.PendingDone mJobMods(k)
        Else
            mJobMods(OwnJobs) = mJobMods(k)
            OwnJobs = OwnJobs + 1
        End If
    Next
End Function

' Splits a command line into arguments; "..." keeps spaces.
Private Function SplitArgs(ByVal Text As String, ByRef Args() As String) As Long
    Dim i As Long, ch As String, cur As String, inQuote As Boolean, has As Boolean, n As Long
    ReDim Args(0 To 15)
    For i = 1 To Len(Text) + 1
        If i <= Len(Text) Then ch = Mid$(Text, i, 1) Else ch = " "
        If ch = """" Then
            inQuote = Not inQuote
            has = True
        ElseIf (ch = " " Or ch = vbTab) And Not inQuote Then
            If has Then
                If n > UBound(Args) Then ReDim Preserve Args(0 To n * 2)
                Args(n) = cur
                n = n + 1
                cur = ""
                has = False
            End If
        Else
            cur = cur & ch
            has = True
        End If
    Next
    SplitArgs = n
End Function

' ---------------------------------------------------------------- the compilation

' The folder of the standard library that the project file Path belongs to, "" for a project of a program. Linux: which system a part for one system is for.
Private Function LibraryOf(ByVal Path As String, ByRef Linux As Boolean) As String
    Dim p As Long, name As String, folder As String
    p = InStrRev(Replace(Path, "\", "/"), "/")
    name = LCase$(Mid$(Path, p + 1))
    If p = 0 Then folder = "." Else folder = Left$(Path, p - 1)
    Select Case name
    Case "ubecore.ube"
    Case "winlib.ube", "linlib.ube"
        p = InStrRev(Replace(folder, "\", "/"), "/")
        If p = 0 Then Exit Function
        folder = Left$(folder, p - 1)
    Case Else
        Exit Function
    End Select
    If Not SourceThere(folder & PathSeparator() & "UBECore.ube") Then Exit Function
    If name <> "ubecore.ube" Then Linux = (name = "linlib.ube")
    LibraryOf = folder
End Function

' Which manifest the program gets, and so whether its controls have the look of today: that of the .res file decides alone, as with VB6, then the
' file of the line Manifest=, then the project's lines (ResFile.AddManifest). Gives "" or an error.
Private Function PickManifest(ByVal Proj As ProjectFile, ByVal Res As ResourceList, ByVal Linux As Boolean) As String
    Dim styled As Boolean, asked As Boolean
    asked = Proj.StylesAsked And Proj.VisualStyles
    If Proj.Component And Not Proj.OutOfProcess And Not Linux And Proj.ManifestPath = "" And Proj.HasManifestLines Then
        Say "ubec: warning: this library gets the settings of the program that uses it: the lines for its manifest, other than VisualStyles, have no effect"
    End If
    If Res.HasManifest(styled) Then
        If asked And Not styled Then Say Proj.ResPath & ": warning: the manifest in this file has no common controls 6: VisualStyles has no effect"
        If Proj.ManifestPath <> "" Or Proj.HasManifestLines Then Say Proj.ResPath & ": warning: the manifest in this file is used: the project's own lines for a manifest have no effect"
        Proj.VisualStyles = styled
    ElseIf LCase$(Proj.ManifestPath) = "none" Then
        Proj.VisualStyles = False
    ElseIf Proj.ManifestPath <> "" And Not Linux Then
        If Not FileExists(Proj.ManifestPath) Then PickManifest = "ubec: error: the manifest " & Proj.ManifestPath & " was not found": Exit Function
        styled = Res.StyledText(ReadTextFile(Proj.ManifestPath))
        If asked And Not styled Then Say Proj.ManifestPath & ": warning: this manifest has no common controls 6: VisualStyles has no effect"
        If Proj.HasManifestLines Then Say Proj.ManifestPath & ": warning: this manifest is used as it is: the project's other lines for a manifest have no effect"
        Proj.VisualStyles = styled
    End If
End Function

Private Function Compile(ByVal InputPath As String, ByRef OutputPath As String, ByVal Linux As Boolean, _
    ByVal Keep As Boolean, ByVal Defines As String, ByVal Debugging As Boolean, ByVal Whole As Boolean, ByVal Library As String, _
    ByVal Bare As Boolean, ByVal Address As String, ByVal Target As Boolean) As Long
    Dim proj As ProjectFile, libRoot As String, msg As String, i As Long, ext As String
    Dim comp As Compilation, diag As Diagnostics, n As Long, res As ResourceList, own As String
    Set proj = New ProjectFile
    If mCheck Then own = LibraryOf(InputPath, Linux)
    mOwnLib = (own <> "")
    Set res = New ResourceList
    ext = LCase$(Mid$(InputPath, InStrRev(InputPath, ".") + 1))
    If ext = "ube" Or ext = "vbp" Then
        msg = proj.Load(InputPath, False)
        If msg <> "" Then Say "ubec: error: " & msg: Compile = 2: Exit Function
    ElseIf ext = "bas" Then
        If Not SourceThere(InputPath) Then Say "ubec: error: " & InputPath & " was not found": Compile = 2: Exit Function
        proj.AddModule ModuleNameOf(InputPath), InputPath, False, False, False
        ReadSettings proj, Linux, Bare, Defines
    Else
        Say "ubec: error: give a .ube, .vbp or .bas file": Compile = 2: Exit Function
    End If
    If mOwnLib Then
        ' (its modules may use what only the library may: they are read as the library, and there is no program)
        Set proj = New ProjectFile
        Library = proj.PathFrom(own, "")
    End If
    For i = 0 To mSetCount - 1
        proj.TakeOption i, mSets(i)
    Next
    If proj.Warnings <> "" Then Say Left$(proj.Warnings, Len(proj.Warnings) - 1)
    If proj.Faults <> "" Then Say Left$(proj.Faults, Len(proj.Faults) - 1): Compile = 1: Exit Function
    If proj.ResPath <> "" Then
        msg = res.Load(proj.ResPath)
        If msg = "" Then msg = res.Sort()
        If msg <> "" Then Say ResFault(InputPath, proj, msg): Compile = 1: Exit Function
    End If
    msg = PickManifest(proj, res, Linux)
    If msg <> "" Then Say msg: Compile = 1: Exit Function
    If proj.Name = "" Then proj.Name = BaseName(InputPath)
    If mLive Then proj.Component = False: proj.OutOfProcess = False: proj.OffersControls = False: proj.Console = False: proj.Bare = False
    If OutputPath = "" Then
        OutputPath = proj.ExeName
        If OutputPath = "" And Not mCheck Then
            Say "ubec: error: name the program to make, or " & IIf(ext = "bas", "write #Set EXENAME=""name"" in the file", "give the project an ExeName32= line")
            Compile = 2
            Exit Function
        End If
        If Linux And Not Bare And Not proj.Bare And LCase$(Right$(OutputPath, 4)) = ".exe" Then OutputPath = Left$(OutputPath, Len(OutputPath) - 4)
        If Linux And (LCase$(Right$(OutputPath, 4)) = ".dll" Or LCase$(Right$(OutputPath, 4)) = ".ocx") Then OutputPath = Left$(OutputPath, Len(OutputPath) - 4) & ".so"
    End If
    If proj.Title = "" Then proj.Title = proj.Name
    mBare = Bare Or proj.Bare
    If mBare Then
        If Address = "" Then Address = proj.Address
        ' (a check has no output: then the project tells)
        ext = LCase$(Right$(IIf(mCheck And proj.ExeName <> "", proj.ExeName, OutputPath), 4))
        msg = BareProblem(proj, ext, Address, Debugging, Target)
        If msg <> "" Then Say "ubec: error: " & msg: Compile = 2: Exit Function
        ' a raw file is made by the way for Linux, a UEFI program by that for Windows, on every system
        Linux = (ext <> ".efi")
        ext = LCase$(Mid$(InputPath, InStrRev(InputPath, ".") + 1))
    ElseIf Address <> "" Then
        Say "ubec: error: -address is for a program without an operating system: it goes with -bare": Compile = 2: Exit Function
    End If
    If Linux And proj.OutOfProcess Then
        ' (nothing on Linux carries calls to objects from one program to another)
        Say InputPath & ": warning: on Linux this makes an ordinary program: other programs cannot use the classes of an ActiveX EXE there"
        proj.Component = False: proj.OutOfProcess = False
    End If
    ' std-lib: the option -library, the project's Library=, or next to the compiler, or one folder up
    mLibFrom = ""                              ' (the IDE compiles many times in one process)
    If Library <> "" Then
        libRoot = proj.PathFrom(Library, "")
        mLibFrom = " (named by the option -library)"
    ElseIf proj.LibraryPath <> "" Then
        libRoot = proj.LibraryPath
        mLibFrom = " (named by Library= in " & proj.LibraryPlace & ")"
    Else
        libRoot = ExeFolder() & PathSeparator() & "std-lib"
        If Not FolderExists(libRoot) Then libRoot = proj.FolderOf(ExeFolder()) & PathSeparator() & "std-lib"
        If Not FolderExists(libRoot) Then Say "ubec: error: std-lib was not found next to the compiler or one folder up": Compile = 2: Exit Function
    End If
    If mLibFrom <> "" And Not FolderExists(libRoot) Then Say "ubec: error: the folder of the standard library " & libRoot & " was not found" & mLibFrom: Compile = 2: Exit Function
    mLibRoot = libRoot
    mKeep = Keep
    msg = proj.Load(libRoot & PathSeparator() & "UBECore.ube", True)
    If msg <> "" Then Say "ubec: error: " & msg & mLibFrom: Compile = 2: Exit Function
    If Linux Then
        msg = proj.Load(libRoot & PathSeparator() & "lin-lib" & PathSeparator() & "LinLib.ube", True)
    Else
        msg = proj.Load(libRoot & PathSeparator() & "win-lib" & PathSeparator() & "WinLib.ube", True)
    End If
    If msg = "" And proj.GtkControls Then
        If mBare Then Say "ubec: error: a program without an operating system has no GTK (GtkControls=1)": Compile = 2: Exit Function
        msg = proj.Load(libRoot & PathSeparator() & "gtk-lib" & PathSeparator() & IIf(Linux, "GtkLinux.ube", "GtkWindows.ube"), True)
        If msg = "" Then msg = proj.Load(libRoot & PathSeparator() & "gtk-lib" & PathSeparator() & "GtkLib.ube", True)
    End If
    If msg <> "" Then Say "ubec: error: " & msg & mLibFrom: Compile = 2: Exit Function

    ' ---- compiler constants: std-lib sees the predefined ones; the program also its CondComp and -d
    ' (-d goes over CondComp)
    Dim libConsts As CondTable, userConsts As CondTable
    Set libConsts = PredefinedConsts(Linux)
    If Debugging Then libConsts.SetConst "DebugBuild", CK_BOOLEAN, -1, ""          ' (only std-lib sees it)
    If proj.GtkControls Then libConsts.SetConst "GtkControls", CK_BOOLEAN, -1, ""
    If mLocks Then libConsts.SetConst "LockCheck", CK_BOOLEAN, -1, ""
    If mEdit <> "" Then libConsts.SetConst "EditBuild", CK_BOOLEAN, -1, ""
    If mBare Then Set userConsts = BareConsts() Else Set userConsts = PredefinedConsts(Linux)
    msg = userConsts.AddList(proj.CondComp)
    If msg <> "" Then Say "ubec: error: " & IIf(ext = "bas", "#Set CONDCOMP: ", "the project's CondComp: ") & msg: Compile = 2: Exit Function
    msg = userConsts.AddList(Defines)
    If msg <> "" Then Say "ubec: error: -d: " & msg: Compile = 2: Exit Function

    n = proj.Count
    For i = 0 To n - 1
        If Not SourceThere(proj.ModPath(i)) Then
            Say "ubec: error: the module file " & proj.ModPath(i) & " was not found" & IIf(proj.ModLibrary(i), mLibFrom, "")
            Compile = 2
            Exit Function
        End If
    Next
    Set diag = New Diagnostics
    TakeCopies proj, libRoot, Linux, diag
    If ReportErrors(diag) Then Compile = 1: Exit Function
    Set mProj = proj
    Set mLibConsts = libConsts
    Set mUserConsts = userConsts
    Set diag = New Diagnostics
    Set comp = ReadProgram(proj, diag, Linux, Debugging, Whole, ext = "bas", proj.FolderOf(InputPath), IIf(Keep, OutputPath & ".references.txt", ""), Nothing)
    If ReportErrors(diag) Then Compile = 1: Exit Function

    Dim setIcon() As Byte, setSize As Long
    If ext = "bas" And Not Linux And Not mBare Then
        ' (a Linux program has no icon in its file, and one of a single .bas file no windows)
        setSize = ReadSetIcon(proj, diag, setIcon)
        If ReportErrors(diag) Then Compile = 1: Exit Function
    End If
    Dim mainProc As Long, server As ComServer
    If mLive Then
        mainProc = comp.NeedRuntime("Lives", "LiveMain")
    ElseIf mOwnLib Then
        mainProc = -1
    Else
        mainProc = FindMain(comp, diag)
    End If
    If ReportErrors(diag) Then Compile = 1: Exit Function
    If proj.Component Then
        ' what others see of it, and the program again with the modules for that (compiler/DESIGN.md "Components")
        Set server = New ComServer
        server.HasMain = (mainProc >= 0)
        Dim bitmaps As String
        For i = 0 To comp.ModuleCount - 1
            If proj.OffersControls And Not Linux And comp.IsControlClass(i) Then
                If comp.Module(i).Exposed Then If AddToolBitmap(res, comp.Module(i).FormData, 30000 + i) Then bitmaps = bitmaps & "|" & CStr(i) & "|"
            End If
        Next
        server.Bitmaps = bitmaps
        If proj.Licensed And proj.OffersControls Then server.LicenseKey = LicenseKeyFor(server, proj, OutputPath, InputPath)
        server.Describe comp, proj, FileNameOf(OutputPath)
        If proj.OlderPath <> "" And proj.OlderMode > 0 And server.Count > 0 Then Set server = KeepOlder(server, comp, proj, FileNameOf(OutputPath))
        If server.Count = 0 And proj.OffersControls Then Say "ubec: error: an ActiveX control project needs a UserControl that others see: one with Attribute VB_Exposed = True (Public)": Compile = 1: Exit Function
        If server.Count = 0 Then Say "ubec: error: an ActiveX " & IIf(proj.OutOfProcess, "EXE", "DLL") & " needs a class that others see: one with Attribute VB_Exposed = True (Instancing PublicNotCreatable or MultiUse)": Compile = 1: Exit Function
        If server.Problems <> "" Then Say Left$(server.Problems, Len(server.Problems) - 1)
        Dim lib() As Byte, libSize As Long
        If mLibraryTo <> "" Then
            libSize = server.ToBytes(lib)
            WriteBytesFile mLibraryTo, lib, libSize
            mLibraryTo = ""
            Exit Function
        End If
        Set diag = New Diagnostics
        Set comp = ReadProgram(proj, diag, Linux, Debugging, Whole, ext = "bas", proj.FolderOf(InputPath), IIf(Keep, OutputPath & ".references.txt", ""), server)
        diag.ForgetWarnings
        If ReportErrors(diag) Then Compile = 1: Exit Function
        libSize = server.ToBytes(lib)
        If Not Linux Then res.AddNamed "TYPELIB", 1, 1033, lib, libSize
        If Not Linux And proj.OutOfProcess Then
            libSize = server.ToWireBytes(lib)
            If libSize > 0 Then res.AddNamed "TYPELIB", 1000, 1033, lib, libSize       ' (SysProxy.WIRE_LIB)
        End If
        If proj.OutOfProcess Then
            mainProc = FindMain(comp, diag)
            For i = 0 To comp.ModuleCount - 1
                If mainProc < 0 And comp.Module(i).ComRoot Then mainProc = comp.FindProcQualified(i, "@ready", i)
            Next
        End If
    End If
    If Not Linux Then
        ' the descriptions of the ActiveX EXEs that it uses (win-lib/SysProxy.bas)
        Dim used() As Byte, usedSize As Long
        For i = 0 To mUsed.UsedPrograms - 1
            usedSize = mUsed.UsedProgram(i, used)
            res.AddNamed "TYPELIB", 2 + i, 1033, used, usedSize
        Next
    End If
    n = comp.ModuleCount

    ' ---- code
    Set mComp = comp
    Dim work As String, llFiles() As String, gen As CodeGen, imports As String, late As String, files As Long
    Dim count As Long, k As Long, classes As Long, lateText As String, lateFor As String, lateDiag As Diagnostics, names As String
    Dim asks As String, called As String, hosts As Boolean, kept As String, stdText As String, stdImports As String
    If Not mUsed Is Nothing Then asks = mUsed.HostAsks(HostNames())
    work = EnvVar("TEMP")
    If work = "" Then work = EnvVar("TMPDIR")
    If work = "" And PathSeparator() = "/" Then work = "/tmp"
    If work = "" Then work = proj.FolderOf(OutputPath)
    work = work & PathSeparator() & "ube-" & CStr(ProcessId())
    If Not mCheck Then MakeFolder work
    If Not mCheck Then mWork = work
    If mLog <> "" Then Say "work " & work        ' (the IDE removes it when it stops the compiler)
    ReDim llFiles(0 To n + 4)
    ReDim mLlFiles(0 To n - 1)
    ReDim mImports(0 To n - 1)
    ReDim mGens(0 To n - 1)
    ReDim mDiags(0 To n - 1)
    For i = 0 To n - 1
        ' (a type library's names may hold any character)
        mLlFiles(i) = work & PathSeparator() & "m" & CStr(i) & "-" & IIf(comp.Module(i).ComKind <> 0, "com", comp.Module(i).ModuleName) & ".ll"
        Set mDiags(i) = New Diagnostics
    Next
    ' the program's modules, and of std-lib what they and the start refer to, in rounds until nothing new comes up
    ' (compiler/DESIGN.md "Only what is used")
#If UBE Then
    Dim noFit As String, level As Long, had As String
    If mPatch <> "" Then
        noFit = comp.FitTo(ReadTextFile(EditFolder(0) & "abilities.txt"))
        level = comp.ComLevel
        If noFit = "" Then noFit = comp.ShapeFault
        If FileExists(EditFolder(comp.PatchNumber - 1) & "made.txt") Then comp.HadText = ReadTextFile(EditFolder(comp.PatchNumber - 1) & "made.txt")
    End If
#End If
    comp.StartWants Whole Or mOwnLib
    If comp.ComLevel < 2 And Not mCheck Then
        For i = 0 To n - 1
            comp.Module(i).KeepNodes                  ' (it may be made a second time, below)
        Next
    End If
    Set gen = New CodeGen
    If Not mOwnLib Then
        lateText = gen.GenerateEntry(comp, mainProc, diag, True)
        gen.GiveWants
    End If
    Do
        count = comp.PendingModules(mJobMods)
        If mCheck Then count = OwnJobs(comp, count): If count = 0 Then Exit Do
        If count > 0 Then
            RunJobs JOB_WORK, count
            For k = 0 To count - 1
                comp.PendingDone mJobMods(k)
            Next
            For k = 0 To count - 1
                mGens(mJobMods(k)).GiveWants
            Next
        Else
            ' the tables and adapters for members found by name when the program runs
            late = comp.HadLate
            classes = 0
            For i = 0 To n - 1
                If Not mGens(i) Is Nothing Then late = late & mGens(i).LateNames
                If comp.ClassWanted(i) Then
                    classes = classes + 1
                    If comp.Module(i).ModuleName = "HostControl" Then hosts = True
                End If
            Next
            called = late
            If comp.HasPages Then late = late & comp.LookNames()
            late = late & comp.BoundNames()
            If comp.DebugBuild And comp.HasCopies Then late = late & "~*|"
            If comp.DebugBuild Then late = late & "*|"          ' the debugger may ask for every member
            ' (other programs may call every member of the program's objects; the designer those of its controls)
            If comp.ComLevel = 2 Or mLive Then late = late & "@|"
            ' (the designer gives the controls that GTK draws the values of the form's file by name: GtkSpot.cls)
            If mLive And proj.GtkControls Then late = late & "*|"
            ' (and its ActiveX controls ask their place on the form, and the form, by name)
            If hosts Then late = late & IIf(AnyControl(late), HostNames(), asks)
            names = late & classes
            If late = "" Or names = lateFor Then
                If Not comp.NeedsCom Or comp.ComLevel = 2 Or mCheck Then Exit Do
                ' something of the library that is in the program needs COM: all is made again, with it (compiler/DESIGN.md "COM")
                comp.TakeCom
                For i = 0 To n - 1
                    comp.Module(i).PutBack
                    If Not mGens(i) Is Nothing Then mGens(i).LetGo
                    Set mGens(i) = Nothing
                    Set mDiags(i) = New Diagnostics
                Next
                comp.StartWants Whole
                Set gen = New CodeGen
                lateText = gen.GenerateEntry(comp, mainProc, New Diagnostics, True)
                gen.GiveWants
                names = ""
                hosts = False
            End If
            lateFor = names
            If names <> "" Then
                Set gen = New CodeGen
                Set lateDiag = New Diagnostics
                lateText = gen.GenerateLate(comp, "|" & late, lateDiag, IIf(mEdit = "", 0, 1))
                gen.GiveWants
                If mEdit <> "" Then
                    ' (std-lib's are a text of their own, which most patches do not need)
                    stdImports = gen.Imports
                    stdText = ""
                    If Not comp.LateIsHad Then
                        Set gen = New CodeGen
                        stdText = gen.GenerateLate(comp, "|" & late, lateDiag, 2)
                        gen.GiveWants
                    End If
                End If
            End If
        End If
    Loop
    If mCheck Then
        For i = 0 To n - 1
            If Not (mBare And diag.Count > 0 And comp.Module(i).IsLibrary) Then diag.AddAll mDiags(i)
            If Not mGens(i) Is Nothing Then mGens(i).LetGo
            Set mGens(i) = Nothing
        Next
        If ReportErrors(diag) Then Compile = 1
        Exit Function
    End If
    If late <> "" Then
        diag.AddAll lateDiag
        If comp.IsComponent And Not comp.OutOfProcess Then lateText = lateText & AsksText(called)
        llFiles(files) = work & PathSeparator() & "late.ll"
        WriteTextFile llFiles(files), lateText
        imports = imports & gen.Imports
        files = files + 1
        If stdText <> "" Then
            llFiles(files) = work & PathSeparator() & "latestd.ll"
            WriteTextFile llFiles(files), stdText
            imports = imports & stdImports
            files = files + 1
        ElseIf mEdit <> "" Then
            kept = kept & "latestd.ll|"
        End If
    End If
    Set gen = New CodeGen
    llFiles(files) = work & PathSeparator() & "entry.ll"
    WriteTextFile llFiles(files), gen.GenerateEntry(comp, mainProc, diag, late <> "")
    files = files + 1
    count = 0
    For i = 0 To n - 1
        If comp.IsHad(i) Then
            kept = kept & FileNameOf(mLlFiles(i)) & "|"
        ElseIf comp.ModuleWanted(i) Then
            mJobMods(count) = i: count = count + 1
        End If
    Next
    RunJobs JOB_FINISH, count
    For k = 0 To count - 1
        i = mJobMods(k)
        llFiles(files) = mLlFiles(i)
        files = files + 1
        imports = imports & mImports(i)
        ' (what the library lacks in a bare program follows from the errors of the program itself)
        If Not (mBare And diag.Count > 0 And comp.Module(i).IsLibrary) Then diag.AddAll mDiags(i)
        Set mGens(i) = Nothing
    Next
    If ReportErrors(diag) Then
        If Not Keep Then RemoveFolder work
        Compile = 1
        Exit Function
    End If
#If UBE Then
    If mPatch <> "" And noFit = "" And comp.ComLevel > level Then noFit = comp.FitTo(level & "|0|0|0|0|0|0||")
    If mEdit <> "" Then mDeclares = DeclarationsOf(comp)
    If mPatch <> "" Then
        ' (the same judge as the IDE's: its reason comes first)
        msg = EditFolder(comp.PatchNumber - 1) & "declares.txt"
        If FileExists(msg) Then
            had = ReadTextFile(msg)
            msg = FirstProblem(ChangeProblems(had, mDeclares, True))
            If msg <> "" Then noFit = msg
            mDeclares = WithGone(had, mDeclares)
        End If
    End If
    If noFit <> "" Then
        If Not Keep Then RemoveFolder work
        Compile = NoPatch(noFit)
        Exit Function
    End If
#End If

    ' ---- resources
    Dim icon As FormFile, iconPath As String, resFile As String, reads As Boolean, shown As Boolean
    For i = 0 To comp.ModuleCount - 1
        If comp.Module(i).FormKind <> "" And LCase$(comp.Module(i).ModuleName) = LCase$(proj.IconForm) Then Set icon = comp.Module(i).FormData
        If comp.Module(i).IsLibrary And comp.Module(i).ModuleName = "SysRes" Then reads = comp.ModuleWanted(i)
        If comp.Module(i).IsLibrary And comp.Module(i).ModuleName = "FormData" Then shown = comp.ModuleWanted(i)
    Next
    If Not icon Is Nothing Then If icon.IconData < 0 Then Set icon = Nothing
    ' UBE's icon for the program of a project that names no other; on Linux only windows show it
    If icon Is Nothing And ext <> "bas" And (proj.OutOfProcess Or Not comp.IsComponent) And (shown Or Not Linux) And Not res.HasIcon Then
        iconPath = libRoot & PathSeparator() & "icon_Ube.ico"
        If Not FileExists(iconPath) Then iconPath = ""        ' (a copy of the library from before it had one)
    End If
    If Not mBare Then AddOwnResources res, proj, FileNameOf(OutputPath), icon, iconPath, setIcon, setSize
    msg = res.Sort()
    If msg <> "" Then
        Say ResFault(InputPath, proj, msg)
        If Not Keep Then RemoveFolder work
        Compile = 1
        Exit Function
    End If

    ' ---- LLVM
#If UBE Then
    If mEdit <> "" And mPatch = "" Then StartFolder 0
#End If
    If mBare Then
        Compile = BuildBare(work, llFiles, files, OutputPath, Not Linux, Address)
    ElseIf Linux Then
        ' only a program that reads its resources has them
        If reads Then
            llFiles(files) = work & PathSeparator() & "resources.ll"
            WriteTextFile llFiles(files), res.TreeText()
            files = files + 1
        End If
        If comp.IsComponent Then
            llFiles(files) = work & PathSeparator() & "typelib.ll"
            WriteTextFile llFiles(files), "target triple = ""x86_64-pc-linux-gnu""" & vbLf & "@UbeTypeLibrary = constant [" & libSize & " x i8] c""" & LlvmBytes(lib, libSize) & _
                """, section """ & TYPELIB_SECTION & """, align 8" & vbLf
            files = files + 1
        End If
#If UBE Then
        If mPatch <> "" Then Compile = BuildPatch(work, llFiles, files, "", comp.Places, comp.Moved, imports, comp.ShapeText, comp.MadeText(called), kept, comp.IsComponent, True)
#End If
        If mPatch = "" Then Compile = BuildLinux(work, llFiles, files, imports, OutputPath, comp.IsComponent)
    Else
        If res.Count > 0 Then
            resFile = work & PathSeparator() & "program.res"
            res.WriteRes resFile
        End If
#If UBE Then
        If mPatch <> "" Then Compile = BuildPatch(work, llFiles, files, resFile, comp.Places, comp.Moved, imports, comp.ShapeText, comp.MadeText(called), kept, comp.IsComponent, False)
#End If
        If mPatch = "" Then Compile = BuildWindows(work, llFiles, files, imports, OutputPath, comp.ConsoleProgram, resFile, comp.IsComponent And Not comp.OutOfProcess)
    End If
#If UBE Then
    If mEdit <> "" And mPatch = "" And Compile = 0 Then
        KeepTexts 0, llFiles, files, resFile
        WriteTextFile EditFolder(0) & "places.txt", comp.DebugBytes & "|" & (comp.DebugBytes + MAP_ROOM)
        WriteTextFile EditFolder(0) & "abilities.txt", comp.Abilities
        WriteTextFile EditFolder(0) & "shapes.txt", comp.ShapeText
        WriteTextFile EditFolder(0) & "made.txt", comp.MadeText(called)
        WriteTextFile EditFolder(0) & "paths.txt", mPaths
        WriteTextFile EditFolder(0) & "declares.txt", mDeclares
    End If
#End If
    If Not Keep Then
        RemoveFolder work & PathSeparator() & "stub"     ' the Linux stand-ins (RemoveFolder takes no subfolders)
        RemoveFolder work
    Else
        Say "ubec: kept the intermediate files in " & work
    End If
End Function

' The key of the project's controls: the one in the license file beside the library or the project, or beside the older component; else a new
' one, and that file beside the library.
Private Function LicenseKeyFor(ByVal Server As ComServer, ByVal Proj As ProjectFile, ByVal OutputPath As String, ByVal InputPath As String) As String
    Dim there As String
    there = WithoutEnding(OutputPath) & ".vbl"
    LicenseKeyFor = Server.KeyIn(there, Proj.Name)
    If LicenseKeyFor <> "" Then Exit Function
    LicenseKeyFor = Server.KeyIn(Proj.FolderOf(InputPath) & PathSeparator() & FileNameOf(there), Proj.Name)
    If LicenseKeyFor = "" And Proj.OlderPath <> "" Then LicenseKeyFor = Server.KeyIn(WithoutEnding(Proj.OlderPath) & ".vbl", Proj.Name)
    If LicenseKeyFor = "" Then LicenseKeyFor = RandomLetters(32)
    If mCheck Then Exit Function
    Server.LicenseKey = LicenseKeyFor
    WriteTextFile there, Server.LicenseFile(Proj.Name)
End Function

Private Function WithoutEnding(ByVal Path As String) As String
    WithoutEnding = Path
    If InStrRev(Path, ".") > InStrRev(Replace(Path, "/", "\"), "\") Then WithoutEnding = Left$(Path, InStrRev(Path, ".") - 1)
End Function

' Describes the component again so that programs made for the older one, which the project names, find what they know (OldLibrary.cls).
Private Function KeepOlder(ByVal Server As ComServer, ByVal Comp As Compilation, ByVal Proj As ProjectFile, ByVal FileName As String) As ComServer
    Dim reader As ComTypes, was As TypeLibrary, now_ As TypeLibrary, b() As Byte, n As Long, older As OldLibrary, w() As String, i As Long
    Set KeepOlder = Server
    Set reader = New ComTypes
    Set was = reader.OlderLibrary(Proj.OlderPath)
    If was Is Nothing Then
        ' (VB6 writes CompatibleMode 1 into every new project; the first time there is no older component)
        If Proj.OlderMode = 2 Then Say Proj.OlderPlace & ": warning: the older component " & Proj.OlderPath & " was not found, or has no type library: programs that were made for it may not work with this one"
        Exit Function
    End If
    n = Server.ToBytes(b)
    Set now_ = New TypeLibrary
    If Not now_.Load(b, n) Then Exit Function
    Set older = New OldLibrary
    older.Compare was, now_, (Proj.OlderMode = 2)
    If Proj.OlderMode = 2 And older.Broken <> "" Then
        w = Split(older.Broken, vbLf)
        For i = 0 To UBound(w) - 1
            Say Proj.OlderPlace & ": warning: programs that were made for the older component must be compiled again if they use " & w(i)
        Next
    End If
    Set KeepOlder = New ComServer
    KeepOlder.HasMain = Server.HasMain
    KeepOlder.Bitmaps = Server.Bitmaps
    KeepOlder.LicenseKey = Server.LicenseKey
    Set KeepOlder.Older = older
    KeepOlder.Describe Comp, Proj, FileName
End Function

' Reads and parses every module (the UBE build does this on several threads), adds those of the type libraries, and finds out what every name
' of a declaration means. Server: what others see of the component that is made; its modules come too.
Private Function ReadProgram(ByVal Proj As ProjectFile, ByVal Diag As Diagnostics, ByVal Linux As Boolean, ByVal Debugging As Boolean, ByVal Whole As Boolean, _
    ByVal OneFile As Boolean, ByVal Folder As String, ByVal ShowIn As String, ByVal Server As ComServer) As Compilation
    Dim comp As Compilation, i As Long, n As Long, mods() As SourceModule, k As Long
    Set comp = New Compilation
    Set ReadProgram = comp
    comp.ProjectName = Proj.Name
    Set comp.Project = Proj
    comp.TargetLinux = Linux
    comp.ConsoleProgram = Proj.Console
    comp.DebugBuild = Debugging
    comp.LockCheck = mLocks
    comp.Edits = (mEdit <> "" And Debugging)
    If mPatch <> "" Then
        comp.Moved = mMoved
        comp.PatchNumber = UBound(Split(mPatch, ",")) + 1
        comp.Shapes = ReadTextFile(EditFolder(comp.PatchNumber - 1) & "shapes.txt")
        comp.HadAbilities = ReadTextFile(EditFolder(0) & "abilities.txt")
    End If

    comp.IsComponent = Proj.Component
    comp.IsLive = mLive
    comp.OutOfProcess = Proj.OutOfProcess
    comp.OwnPerThread = (Proj.ThreadsApart And Not mLive)
    comp.Bare = mBare
    comp.Efi = mBare And Not Linux
    comp.CheckOnly = mCheck
    comp.CheckLibrary = mOwnLib
    Set mUsed = New ComTypes
    mFar = ""
    n = Proj.Count
    If Server Is Nothing Then ReDim mMods(0 To n - 1)              ' (else those of the first time: std-lib's are used again, JOB_PARSE)
    ReDim mDiags(0 To n - 1)
    For i = 0 To n - 1
        Set mDiags(i) = New Diagnostics
    Next
    mOwnCallNew = False
    RunJobs JOB_PARSE, n
    TakeOwnWords Proj, n
    ReDim mods(0 To n - 1)
    For i = 0 To n - 1
        Set mods(i) = mMods(i)
        If Proj.Component And Server Is Nothing And mods(i).IsLibrary Then mods(i).KeepNodes        ' (a component is read a second time)
        Diag.AddAll mDiags(i)
        If mods(i).OptionConsole > 0 Then
            If OneFile And Not mods(i).IsLibrary Then
                comp.ConsoleProgram = True
            Else
                Diag.Add mods(i).FileName, mods(i).OptionConsole, "Option Console works only in a program of a single .bas file; in a project, " & _
                    "Console=Yes in the project file makes a console program"
            End If
        End If
    Next
    For i = 0 To n - 1
        If Not OneFile And Not mods(i).IsLibrary Then
            For k = 0 To mods(i).SetCount - 1
                If LCase$(mods(i).SetName(k)) = "icon" Then
                    Diag.Warn mods(i).FileName, mods(i).SetLine(k), "#Set ICON is for a program of a single .bas file, and is left out here: a project's icon is that of its IconForm, or in its ResFile32"
                Else
                    Diag.Warn mods(i).FileName, mods(i).SetLine(k), "#Set is for a program of a single .bas file, and is left out here: write " & mods(i).SetName(k) & " in the project file"
                End If
            Next
        End If
        comp.AddModule mods(i), Proj.ModInternal(i)
    Next
    For i = 0 To n - 1
        If Not mods(i).FormData Is Nothing Then TakeHosts Proj, mods(i)
    Next
    If (Proj.RefCount > 0 Or Proj.HostCount > 0 Or mFar <> "" Or Not Server Is Nothing) And Diag.Count = 0 Then
        AddReferences Proj, mods, n, comp, Diag, Linux, Folder, ShowIn, Whole, Server
    Else
        mUsed.Folder = Folder
        AddTexts mUsed, mods, n
    End If
    If Diag.Count = 0 Then comp.CheckModuleNames Diag
    If Diag.Count = 0 Then comp.CollectDeclarations Diag
    If Diag.Count = 0 And Debugging Then comp.AddDeclareCalls
    If Diag.Count = 0 Then comp.DropQualifiers
    If Diag.Count = 0 Then comp.NamesInCopies
    If Diag.Count = 0 Then comp.LookForLocks
    If Diag.Count = 0 Then comp.FindBases Diag
    If Diag.Count = 0 Then comp.AddImplicits Diag
    If Diag.Count = 0 Then comp.LinkFaces
    If Diag.Count = 0 Then comp.ResolveTypes Diag
    If Diag.Count = 0 Then comp.PartNames
    If Diag.Count = 0 Then comp.CheckDeclarations Diag
    If Diag.Count = 0 Then comp.MakeVersions
    If Diag.Count = 0 Then comp.PlaceThreadVars Diag
    If Debugging Then comp.PlaceDebug
    If Diag.Count = 0 Then comp.LookForCom
End Function

' A Public procedure CallNew of one module is what the word means in all of the program's (the nearest definition), but only the parser tells
' the word from a name: the modules that took it for UBE's are read again.
Private Sub TakeOwnWords(ByVal Proj As ProjectFile, ByVal Count As Long)
    Dim i As Long
    For i = 0 To Count - 1
        If mMods(i).GivesCallNew And Not Proj.ModLibrary(i) Then mOwnCallNew = True
    Next
    If Not mOwnCallNew Then Exit Sub
    For i = 0 To Count - 1
        If mMods(i).SaysCallNew And Not Proj.ModLibrary(i) Then
            Set mDiags(i) = New Diagnostics
            Set mMods(i) = ParseOne(Proj, i, mDiags(i), mUserConsts)
        End If
    Next
End Sub

Private Function ResFault(ByVal Path As String, ByVal Proj As ProjectFile, ByVal Text As String) As String
    ResFault = Path & "(" & Proj.ResLine & "): error: " & Text
End Function

Private Function FileNameOf(ByVal Path As String) As String
    Dim p As Long
    p = InStrRev(Path, "\")
    If InStrRev(Path, "/") > p Then p = InStrRev(Path, "/")
    FileNameOf = Mid$(Path, p + 1)
End Function

' Milliseconds as seconds with two decimals ("1.07"), cut, not rounded.
Private Function Seconds(ByVal Ms As Long) As String
    Dim cs As Long
    If Ms < 0 Then Ms = 0
    cs = Ms \ 10
    Seconds = CStr(cs \ 100) & "." & Right$("0" & CStr(cs Mod 100), 2)
End Function

' The module's name: Attribute VB_Name at the head of its file (after a form's header, which may be long).
Public Function ModuleNameOf(ByVal Path As String) As String
    Dim text As String, p As Long, q As Long
    ModuleNameOf = BaseName(Path)
    text = SourceText(Path)
    p = InStr(1, LCase$(text), "attribute vb_name = """)
    If p > 0 Then
        p = p + Len("Attribute VB_Name = """)
        q = InStr(p, text, """")
        If q > p Then ModuleNameOf = Mid$(text, p, q - p)
    End If
End Function

' The compiler constants every module of a program for this target sees (vb6-lang/01-language.md
' "Predefined compiler constants"). Win32 is the number 1, as VB6 measured; the others are True.
Private Function PredefinedConsts(ByVal Linux As Boolean) As CondTable
    Dim t As CondTable
    Set t = New CondTable
    If Linux Then
        t.SetConst "Linux", CK_BOOLEAN, -1, ""
    Else
        t.SetConst "Win32", CK_NUMBER, 1, ""
        t.SetConst "Win64", CK_BOOLEAN, -1, ""
    End If
    t.SetConst "VBA7", CK_BOOLEAN, -1, ""
    t.SetConst "UBE", CK_BOOLEAN, -1, ""
    Set PredefinedConsts = t
End Function

' What the modules of a bare program see: neither system.
Private Function BareConsts() As CondTable
    Dim t As CondTable
    Set t = New CondTable
    t.SetConst "Bare", CK_BOOLEAN, -1, ""
    t.SetConst "VBA7", CK_BOOLEAN, -1, ""
    t.SetConst "UBE", CK_BOOLEAN, -1, ""
    Set BareConsts = t
End Function

' Why the project cannot be a program without an operating system; Ext: the last 4 characters of the output.
Private Function BareProblem(ByVal Proj As ProjectFile, ByVal Ext As String, ByVal Address As String, ByVal Debugging As Boolean, ByVal Target As Boolean) As String
    Dim i As Long
    Const NAMED As String = "a program without an operating system (-bare, Bare=Yes) "
    If Debugging Then BareProblem = NAMED & "cannot have -debug: the debugger needs a system": Exit Function
    If Target Then BareProblem = NAMED & "has no -target: an output with the ending .efi is a UEFI program, any other a raw file": Exit Function
    If Proj.Component Then BareProblem = NAMED & "cannot be an ActiveX component": Exit Function
    If Proj.HostCount > 0 Then BareProblem = NAMED & "cannot have ActiveX controls (Object=)": Exit Function
    If Proj.ResPath <> "" Then BareProblem = NAMED & "cannot have resources (ResFile32=)": Exit Function
    If Ext = ".exe" Then BareProblem = NAMED & "is a raw file or, with the ending .efi, a UEFI program: it cannot be an .exe": Exit Function
    If Ext = ".efi" And Address <> "" Then BareProblem = "a UEFI program has no address of its own: the firmware chooses one": Exit Function
    For i = 0 To Proj.Count - 1
        If Proj.ModClass(i) Then
            BareProblem = NAMED & "has only standard modules: " & Proj.ModPath(i) & " is a " & IIf(Proj.ModForm(i), "form", "class")
            Exit Function
        End If
    Next
    Proj.RefCount = 0            ' (VB6 writes one into every project)
End Function

' ---------------------------------------------------------------- jobs

' Does jobs 0 to Count - 1 of a stage: on up to MAX_WORKERS threads in the UBE builds, in order in the seed.
Private Sub RunJobs(ByVal Kind As Long, ByVal Count As Long)
    Dim k As Long
#If UBE Then
    Dim w As Long, n As Long, ts() As Thread, ok As Boolean, failed As Long, what As String
    n = ProcessorCount()
    If n > MAX_WORKERS Then n = MAX_WORKERS
    If mMostWorkers > 0 And n > mMostWorkers Then n = mMostWorkers
    If n > Count Then n = Count
    If n <= 1 Then
        For k = 0 To Count - 1
            DoJob Kind, k
        Next
        Exit Sub
    End If
    mNextJob = 0
    mJobCount = Count
    ReDim ts(1 To n)
    For w = 1 To n
        Set ts(w) = CallNew Worker(Kind)
    Next
    ' Wait raises the error that ended a worker. It is kept until all have ended: the IDE goes on after it, and lets go what they work on.
    For w = 1 To n
        On Error Resume Next
        ok = ts(w).Wait
        If Err.Number <> 0 And failed = 0 Then failed = Err.Number: what = Err.Description
        On Error GoTo 0
    Next
    If failed <> 0 Then Err.Raise failed, , what
#Else
    For k = 0 To Count - 1
        DoJob Kind, k
    Next
#End If
End Sub

#If UBE Then
' A worker thread: takes the next job until none is left.
Private Sub Worker(ByVal Kind As Long)
    Dim k As Long
    Do
        k = AtomicAdd(mNextJob, 1) - 1
        If k >= mJobCount Then Exit Do
        DoJob Kind, k
    Loop
End Sub
#End If

Private Sub DoJob(ByVal Kind As Long, ByVal K As Long)
    Select Case Kind
    Case JOB_PARSE
        If mProj.ModLibrary(K) Then
            If Not mMods(K) Is Nothing Then
                If mMods(K).Keeps Then mMods(K).PutBack: Exit Sub
            End If
            Set mMods(K) = ParseOne(mProj, K, mDiags(K), mLibConsts)
        Else
            Set mMods(K) = ParseOne(mProj, K, mDiags(K), mUserConsts)
        End If
    Case JOB_WORK
        StartModule mJobMods(K)
        mGens(mJobMods(K)).Work
    Case JOB_FINISH
        StartModule mJobMods(K)
        WriteTextFile mLlFiles(mJobMods(K)), mGens(mJobMods(K)).Finish()
        mImports(mJobMods(K)) = mGens(mJobMods(K)).Imports
    Case JOB_TOOL
        If mToolFile(K) = "" Then mToolRc(K) = RunTool(mToolCmd(K)) Else MakeObject K
    End Select
End Sub

Private Sub StartModule(ByVal M As Long)
    If mGens(M) Is Nothing Then
        Set mGens(M) = New CodeGen
        mGens(M).Start mComp, M, mDiags(M)
    End If
End Sub

Private Sub MakeObject(ByVal K As Long)
#If UBE Then
    Dim kept As String, obj As String
    obj = ObjectOf(mToolFile(K))
    kept = CacheName(mToolFile(K), mToolCmd(K))
    If CacheTake(kept, obj) Then mToolRc(K) = 0: Exit Sub
    mToolRc(K) = RunTool(mToolCmd(K))
    If mToolRc(K) = 0 Then CacheGive kept, obj
#Else
    mToolRc(K) = RunTool(mToolCmd(K))
#End If
End Sub

Private Function ObjectOf(ByVal LlFile As String) As String
    ObjectOf = Left$(LlFile, Len(LlFile) - 3) & ".obj"
End Function

' Runs clang with Options on LlFiles(0 to Count - 1) as jobs; the first that failed, or -1.
Private Function RunClang(ByVal Options As String, ByRef LlFiles() As String, ByVal Count As Long) As Long
    Dim k As Long
    StartTools Count
    For k = 0 To Count - 1
        mToolFile(k) = LlFiles(k)
        mToolCmd(k) = LlvmTool("clang") & Options & " -o " & Quote(ObjectOf(LlFiles(k))) & " " & Quote(LlFiles(k))
    Next
#If UBE Then
    CacheStart LlvmTool("clang")
#End If
    RunClang = RunTools(Count)
End Function

Private Sub StartTools(ByVal Count As Long)
    ReDim mToolCmd(0 To Count)
    ReDim mToolRc(0 To Count)
    ReDim mToolFile(0 To Count)
End Sub

' Runs the first Count commands of mToolCmd as jobs; the first that failed, or -1.
Private Function RunTools(ByVal Count As Long) As Long
    Dim k As Long
    RunJobs JOB_TOOL, Count
    RunTools = -1
    For k = 0 To Count - 1
        If mToolRc(k) <> 0 Then RunTools = k: Exit Function
    Next
End Function

Private Function ParseOne(ByVal Proj As ProjectFile, ByVal i As Long, ByVal Diag As Diagnostics, _
    ByVal Consts As CondTable) As SourceModule
    Dim sm As SourceModule, lx As Lexer, ps As Parser, ff As FormFile, text As String
    Set sm = New SourceModule
    sm.FileName = Proj.ModPath(i)
    sm.ModuleName = Proj.ModName(i)
    sm.IsLibrary = Proj.ModLibrary(i)
    ' A program may have a module of the same name as one of std-lib's (as a VB6 module may share a name
    ' with VBA's): "~" cannot be in a name, so their symbols stay apart.
    If sm.IsLibrary Then sm.SymbolName = "std~" & sm.ModuleName Else sm.SymbolName = sm.ModuleName
    sm.IsClass = Proj.ModClass(i)
    sm.OwnCallNew = mOwnCallNew
    If Proj.ModOuter(i) Then text = sm.TakeOuter(Proj.ModName(i - 1)) Else text = SourceText(Proj.ModPath(i))
    If Proj.ModForm(i) Then
        Set ff = New FormFile
        ff.OwnControls = Proj.ControlNames
        ff.HasGtk = Proj.GtkControls
        ff.OwnPages = Proj.PageNames
        ff.IsControl = Proj.ModOuter(i + 1)
        ff.IsPage = Proj.ModPage(i)
        ff.IsDocument = Proj.ModDoc(i)
        ff.DocNames = Proj.DocNames
        text = ff.Convert(text, sm.FileName, Diag)
        sm.FormKind = ff.BaseClass
        sm.Predeclared = ff.Predeclared
        sm.PageNames = ff.PageNames
        sm.LookNames = ff.LookNames
        sm.BoundNames = ff.BoundNames
        If (ff.IsControl And Proj.OffersControls) Or (ff.IsDocument And Proj.Component) Then
            sm.Exposed = ff.Exposed
            sm.NotCreatable = ff.NotCreatable
            If ff.Description <> "" Then sm.AddNote "", "vb_description", ff.Description
        End If
        sm.TakeMadeLines ff
    End If
    If sm.IsClass And Not sm.IsLibrary And Not Proj.ModForm(i) And Not Proj.ModOuter(i) Then text = sm.TakeBehaviors(text)
    If sm.IsLibrary And Proj.CopyCount > 0 Then
        If mCopyText(i) <> "" Then text = mCopyText(i): sm.CopyAt = mCopyAt(i): sm.CopyFile = mCopyFile(i)
    End If
    Set lx = New Lexer
    lx.Tokenize sm, text, Diag, Consts
    If sm.CopyAt > 0 Then sm.MarkCopyNames mCopyNames(i)
    Set ps = New Parser
    ps.ParseModule sm, Diag
    Set ParseOne = sm
End Function

' The project's copies of procedures of the library (LibraryCopy=; LibraryCopies.bas): the text of each module that has some, with them after its own.
Private Sub TakeCopies(ByVal Proj As ProjectFile, ByVal Root As String, ByVal Linux As Boolean, ByVal Diag As Diagnostics)
    Dim k As Long, i As Long, path As String, other As String, w As String
    ForgetCopyPlaces
    If Proj.CopyCount = 0 Then Exit Sub
    ReDim mCopyText(0 To Proj.Count): ReDim mCopyAt(0 To Proj.Count): ReDim mCopyNames(0 To Proj.Count): ReDim mCopyFile(0 To Proj.Count)
    For k = 0 To Proj.CopyCount - 1
        path = Proj.PathFrom(Proj.CopyFrom(k), Root)
        For i = 0 To Proj.Count - 1
            If Proj.ModLibrary(i) Then If LCase$(Proj.ModPath(i)) = LCase$(path) Then Exit For
        Next
        If i < Proj.Count Then
            mCopyText(i) = WithCopies(SourceText(Proj.ModPath(i)), SourceText(Proj.CopyTo(k)), Proj.CopyTo(k), Proj.ModName(i), Diag, mCopyAt(i), mCopyNames(i))
            mCopyFile(i) = Proj.CopyTo(k)
            If mCopyText(i) <> "" Then AddCopyPlace Proj.ModPath(i), mCopyAt(i), Proj.CopyTo(k)
        Else
            ' a file of the other system's part of the library
            w = LCase$(Left$(Proj.CopyFrom(k), 8))
            If w = IIf(Linux, "win-lib/", "lin-lib/") And SourceThere(path) Then
                other = IIf(Linux, "lin-lib/", "win-lib/") & LCase$(Mid$(Proj.CopyFrom(k), 9))
                For i = 0 To Proj.CopyCount - 1
                    If LCase$(Proj.CopyFrom(i)) = other Then Exit For
                Next
                If i = Proj.CopyCount Then Diag.WarnAt Proj.CopyPlace(k), "what " & Proj.CopyTo(k) & " changes is changed for " & IIf(Linux, "Windows", "Linux") & " only; for " & IIf(Linux, "Linux", "Windows") & " the library's own is used"
            Else
                Diag.AddAt Proj.CopyPlace(k), "the library has no file " & Proj.CopyFrom(k)
            End If
        End If
    Next
End Sub

' The program's texts: Controls.Add("Library.Class", ...).
Private Sub AddTexts(ByVal To1 As ComTypes, ByRef Mods() As SourceModule, ByVal Count As Long)
    Dim i As Long, k As Long
    For i = 0 To Count - 1
        If Not Mods(i).IsLibrary Then
            For k = 0 To Mods(i).TokCount - 1
                If Mods(i).TokKind(k) = TK_STRING Then To1.AddText Mods(i).TokText(k)
            Next
        End If
    Next
End Sub

' Reads the type libraries of the project's Reference= lines and adds what the program uses of them to Comp as modules (ComTypes).
' ShowIn: a file that gets the source that was made for them.
Private Sub AddReferences(ByVal Proj As ProjectFile, ByRef Mods() As SourceModule, ByVal Count As Long, ByVal Comp As Compilation, ByVal Diag As Diagnostics, _
    ByVal Linux As Boolean, ByVal Folder As String, ByVal ShowIn As String, ByVal Whole As Boolean, ByVal Server As ComServer)
    Dim ct As ComTypes, i As Long, k As Long, sm As SourceModule, lx As Lexer, ps As Parser, all As String
    Set ct = New ComTypes
    ct.Whole = Whole
    ct.Folder = Folder
    ct.Parts = mParts
    For i = 0 To Proj.RefCount - 1
        ct.AddReference Proj.Reference(i), Proj.ReferencePlace(i)
    Next
    ct.ForLinux = Linux
    For i = 0 To Proj.HostCount - 1
        ct.AddHost Proj.HostLine(i), Proj.HostPlace(i)
    Next
    ct.AddControls mFar
    If Not Server Is Nothing Then
        ct.Problems = ""          ' (the first time showed them)
        ct.AddOwn Server
    End If
    If ct.Problems <> "" Then Say Left$(ct.Problems, Len(ct.Problems) - 1)
    AddTexts ct, Mods, Count
    For i = 0 To Count - 1
        If Not Mods(i).IsLibrary Then
            For k = 0 To Mods(i).TokCount - 1
                If Mods(i).TokKind(k) = TK_IDENT Then
                    ct.AddName Mods(i).TokText(k)
                    If k + 3 < Mods(i).TokCount Then
                        If LCase$(Mods(i).TokText(k)) = "implements" Then ct.AddImplements Mods(i).TokText(IIf(Mods(i).TokText(k + 2) = ".", k + 3, k + 1))
                    End If
                End If
            Next
        End If
    Next
    ct.Problems = ""
    ct.Generate
    If ct.Problems <> "" And Server Is Nothing Then Say Left$(ct.Problems, Len(ct.Problems) - 1)
    Set mUsed = ct
    For i = 0 To ct.Count - 1
        Set sm = ct.NewModule(i)
        If ShowIn <> "" Then all = all & "' ---- " & sm.ModuleName & vbCrLf & Replace(ct.ModuleText(i), vbLf, vbCrLf)
        Set lx = New Lexer
        lx.Tokenize sm, ct.ModuleText(i), Diag, mLibConsts
        Set ps = New Parser
        ps.ParseModule sm, Diag
        Comp.AddModule sm, False
    Next
    If ShowIn <> "" Then WriteTextFile ShowIn, all
End Sub

' Controls.Add makes a control in the program that is not known here (CodeGen.NoteProgID). Late: the names called late, "name|name|".
Private Function AnyControl(ByVal Late As String) As Boolean
    Dim p() As String, i As Long, id As String
    p = Split(Late, "|")
    For i = 0 To UBound(p)
        If Left$(p(i), 1) = ANY_CONTROL Then
            id = Mid$(p(i), 2)
            If id = "" Or mUsed Is Nothing Then AnyControl = True: Exit Function
            If mUsed.ControlFile(mUsed.TextLike(id)) = "" Then AnyControl = True: Exit Function
        End If
    Next
End Function

' What an ActiveX control may ask by name through Extender and Parent, when its library does not say what it asks (ComTypes.HostAsks).
Private Function HostNames() As String
    HostNames = "name|parent|container|object|left|top|width|height|visible|enabled|index|tag|tooltiptext|tabindex|tabstop|helpcontextid|" & _
        "whatsthishelpid|default|cancel|align|causesvalidation|move|setfocus|zorder|dragmode|dragicon|drag|" & _
        "controls|count|item|hwnd|hdc|caption|icon|activecontrol|windowstate|mousepointer|backcolor|forecolor|font|refresh|show|hide|" & _
        "scalemode|scaleleft|scaletop|scalewidth|scaleheight|scalex|scaley|"
End Function

' What the component's own code calls by name, for the programs that use it (ComTypes.AsksOf): a constant in late.ll that the linker keeps.
Private Function AsksText(ByVal Names As String) As String
    Dim p() As String, i As Long, s As String, list As String
    p = Split(Names, "|")
    s = "|"
    For i = 0 To UBound(p) - 1
        If p(i) <> "" And (p(i) = "*" Or InStr(p(i), STD_MARK) = 0) Then If InStr(s, "|" & p(i) & "|") = 0 Then s = s & p(i) & "|"
    Next
    s = ASKS_MARK & s
    For i = 1 To Len(s)
        list = list & "i16 " & AscW(Mid$(s, i, 1)) & ", "
    Next
    AsksText = "@ube.asks = constant [" & (Len(s) + 1) & " x i16] [" & list & "i16 0], align 2" & vbLf & _
        "@llvm.used = appending global [1 x ptr] [ptr @ube.asks], section ""llvm.metadata""" & vbLf
End Function

' The Object= lines of the form Form, and the ActiveX controls on it.
Private Sub TakeHosts(ByVal Proj As ProjectFile, ByVal Form As SourceModule)
    Dim list() As String, i As Long
    list = Split(Form.FormData.HostLines, vbLf)
    For i = 0 To UBound(list) - 1
        Proj.AddHost Mid$(list(i), InStr(list(i), " ") + 1), Form.FileName, Val(list(i))
    Next
    mFar = mFar & Form.FormData.FarControls
End Sub

Private Function ReportErrors(ByVal Diag As Diagnostics) As Boolean
    Dim i As Long
    For i = 0 To Diag.Warnings - 1
        Say Diag.Warning(i)
    Next
    Diag.ForgetWarnings
    For i = 0 To Diag.Count - 1
        Say Diag.Item(i)
    Next
    ReportErrors = (Diag.Count > 0)
End Function

' The #Set lines of the program's single .bas file, before it is compiled: some tell what to compile it for. Errors in how they are
' written are reported when it is read again.
Private Sub ReadSettings(ByVal Proj As ProjectFile, ByVal Linux As Boolean, ByVal Bare As Boolean, ByVal Defines As String)
    Dim first As ProjectFile, sm As SourceModule, text As String
    text = SourceText(Proj.ModPath(0))
    If InStr(text, "#") = 0 Or InStr(LCase$(text), "set") = 0 Then Exit Sub
    Set sm = SettingsOf(Proj.ModPath(0), text, Linux, Bare, "", Defines)
    If sm.SetCount = 0 Then Exit Sub
    Set first = New ProjectFile
    first.TakeSettings sm
    ' the file sees the constants that these two give, also in the #If around another #Set
    If (first.Bare And Not Bare) Or first.CondComp <> "" Then Set sm = SettingsOf(Proj.ModPath(0), text, Linux, Bare Or first.Bare, first.CondComp, Defines)
    Proj.TakeSettings sm
End Sub

Private Function SettingsOf(ByVal Path As String, ByVal Text As String, ByVal Linux As Boolean, ByVal Bare As Boolean, ByVal CondComp As String, _
    ByVal Defines As String) As SourceModule
    Dim consts As CondTable, lx As Lexer, msg As String
    If Bare Then Set consts = BareConsts() Else Set consts = PredefinedConsts(Linux)
    msg = consts.AddList(CondComp)
    msg = consts.AddList(Defines)              ' (what is wrong in them is reported later)
    Set SettingsOf = New SourceModule
    SettingsOf.FileName = Path
    Set lx = New Lexer
    lx.Tokenize SettingsOf, Text, New Diagnostics, consts
End Function

' The icon that the program's #Set ICON names, as the bytes of an icon file, and how many they are; 0 when it has none.
Private Function ReadSetIcon(ByVal Proj As ProjectFile, ByVal Diag As Diagnostics, ByRef B() As Byte) As Long
    Dim n As Long, p As String, why As String
    If Proj.IconLine = 0 Then Exit Function
    p = Proj.PathFrom(Proj.IconPath, Proj.FolderOf(Proj.ModPath(0)))
    If p = "" Then
        why = "#Set ICON names no file"
    ElseIf Not FileExists(p) Then
        why = "the icon file " & p & " was not found"
    Else
        n = ReadBytesFile(p, B)
        why = MakeIcon(B, n)
        If why <> "" Then why = "the icon file " & p & " " & why
    End If
    If why <> "" Then Diag.Add Proj.ModPath(0), Proj.IconLine, why Else ReadSetIcon = n
End Function

' The program starts in Sub Main() or Function Main() As Long, which must be in one module of the
' program (owner, 2026-12-26).
Private Function FindMain(ByVal Comp As Compilation, ByVal Diag As Diagnostics) As Long
    Dim i As Long, mm As SourceModule, nd As Long, found As Long, cnt As Long
    found = -1
    For i = 0 To Comp.ProcCount - 1
        Set mm = Comp.Module(Comp.ProcModule(i))
        If Not mm.IsLibrary And Not Comp.ProcIsDeclare(i) Then
            nd = Comp.ProcNode(i)
            If LCase$(mm.Text(nd)) = "main" Then
                cnt = cnt + 1
                If cnt = 1 Then found = i
                If cnt = 2 Then Diag.Add mm.FileName, mm.NodeLine(nd), "the program has more than one Main"
                If mm.A(nd) <> 0 And Not mBare Then Diag.Add mm.FileName, mm.NodeLine(nd), "Main has no parameters"
                If (mm.Flags(nd) And PF_FUNCTION) <> 0 And mm.TypeId(nd) <> TY_LONG And Not mBare Then
                    Diag.Add mm.FileName, mm.NodeLine(nd), "Main is Sub Main() or Function Main() As Long"
                End If
            End If
        End If
    Next
    If found < 0 And Not Comp.IsComponent Then Diag.Add "ubec", 0, "the program has no Sub Main() or Function Main() As Long"
    FindMain = found
End Function

' The files Objs (each after a line break) in a file that the linker reads: a command line has room for some hundred only.
' In quotation marks on every system: lld-link knows no others.
Private Function ListFile(ByVal Work As String, ByVal Objs As String) As String
    WriteTextFile Work & PathSeparator() & "objects.txt", Mid$(Objs, 2)
    ListFile = Quote("@" & Work & PathSeparator() & "objects.txt")
End Function

' ---------------------------------------------------------------- Windows

' What a tool's exit code says; -1: there is no such tool (Windows), 127: the same from the Linux shell.
Private Function Failure(ByVal Tool As String, ByVal Code As Long, Optional ByVal Doing As String) As String
    If Code = -1 Or Code = 127 Then
        Failure = Tool & " was not found. UBE-Basic needs LLVM (llvm.org)" & IIf(PathSeparator() = "\", ", in C:\Program Files\LLVM or on the PATH", ", on the PATH")
    Else
        Failure = Tool & " failed (" & Code & ")" & IIf(Doing = "", "", " on " & Doing)
    End If
End Function

' (On the PATH with its ending: for Windows the ".lld" of ld.lld is one, and it adds none.)
Private Function LlvmTool(ByVal Name As String) As String
    Dim p As String
    p = "C:\Program Files\LLVM\bin\" & Name & ".exe"
    If FileExists(p) Then LlvmTool = Quote(p) Else LlvmTool = Name & IIf(PathSeparator() = "\", ".exe", "")
End Function

Private Function BuildWindows(ByVal Work As String, ByRef LlFiles() As String, ByVal Count As Long, _
    ByVal Imports As String, ByVal OutputPath As String, ByVal Console As Boolean, ByVal ResFile As String, ByVal IsDll As Boolean) As Long
    Dim i As Long, objs As String, cmd As String, rc As Long, libs As String
    cmd = ImportLibraries(Work, Imports & "ntdll|memmove" & vbLf & "ntdll|memcpy" & vbLf & "ntdll|memset" & vbLf, libs)
    If cmd <> "" Then Say "ubec: error: " & cmd: BuildWindows = 2: Exit Function
    ' compile each module
    For i = 0 To Count - 1
        objs = objs & vbLf & """" & ObjectOf(LlFiles(i)) & """"
    Next
    i = RunClang(" --target=x86_64-pc-windows-msvc -c -O2 -ffunction-sections -fdata-sections -Wno-override-module", LlFiles, Count)
    If i >= 0 Then Say "ubec: error: " & Failure("clang", mToolRc(i), LlFiles(i)): BuildWindows = 2: Exit Function
    ' link
    Dim subsystem As String, map As String
    If Console Then subsystem = "console" Else subsystem = "windows"
    If mEdit <> "" Then map = ",noicf /map:" & Quote(EditFolder(0) & "program.map")
    cmd = LlvmTool("lld-link") & " /nologo /entry:UbeEntry /subsystem:" & subsystem & " /nodefaultlib /opt:ref" & map & " /Brepro" & _
        " /stack:16777216,65536 /out:" & Quote(OutputPath) & " " & ListFile(Work, objs) & libs
    If IsDll Then cmd = cmd & " /dll /noimplib /base:0x11000000"
    If ResFile <> "" Then cmd = cmd & " " & Quote(ResFile)
    rc = RunTool(cmd)
    If rc <> 0 Then Say "ubec: error: " & Failure("lld-link", rc): BuildWindows = 2: Exit Function
End Function

' Import libraries for the system DLLs the program calls, made from .def files (no Windows SDK). Imports: lines "library|name". Libs: for the linker's
' command line. "" or what failed.
Private Function ImportLibraries(ByVal Work As String, ByVal Imports As String, ByRef Libs As String) As String
    Dim i As Long, lines() As String, libNames As String, lib As String, entry As String, p As Long
    lines = Split(Imports, vbLf)
    libNames = "|"
    For i = 0 To UBound(lines)
        p = InStr(lines(i), "|")
        If p > 0 Then
            lib = Left$(lines(i), p - 1)
            If LCase$(Right$(lib, 4)) = ".dll" Then lib = Left$(lib, Len(lib) - 4)
            If InStr(libNames, "|" & lib & "|") = 0 Then libNames = libNames & lib & "|"
        End If
    Next
    Dim names() As String, k As Long, def As String, tools As Long
    names = Split(Mid$(libNames, 2), "|")
    StartTools UBound(names) + 1
    For k = 0 To UBound(names)
        If names(k) <> "" Then
            def = "LIBRARY " & names(k) & IIf(InStr(names(k), ".") > 0, "", ".dll") & vbCrLf & "EXPORTS" & vbCrLf
            Dim seen As String
            seen = "|"
            For i = 0 To UBound(lines)
                p = InStr(lines(i), "|")
                If p > 0 Then
                    lib = Left$(lines(i), p - 1)
                    If LCase$(Right$(lib, 4)) = ".dll" Then lib = Left$(lib, Len(lib) - 4)
                    entry = Mid$(lines(i), p + 1)
                    If lib = names(k) And InStr(seen, "|" & entry & "|") = 0 Then
                        def = def & "  " & entry
                        If Left$(entry, 1) = "#" Then def = def & " @" & Mid$(entry, 2) & " NONAME"      ' (Alias "#133": by its number)
                        def = def & vbCrLf
                        seen = seen & entry & "|"
                    End If
                End If
            Next
            WriteTextFile Work & PathSeparator() & names(k) & ".def", def
            mToolCmd(tools) = LlvmTool("llvm-lib") & " /nologo /machine:x64 /def:" & Quote(Work & PathSeparator() & names(k) & ".def") & _
                " /out:" & Quote(Work & PathSeparator() & names(k) & ".lib")
            tools = tools + 1
            Libs = Libs & " " & Quote(Work & PathSeparator() & names(k) & ".lib")
        End If
    Next
    i = RunTools(tools)
    If i >= 0 Then ImportLibraries = Failure("llvm-lib", mToolRc(i))
End Function

' ---------------------------------------------------------------- changing the running program (compiler/DESIGN.md "Changing code in break mode")

Private Function EditFolder(ByVal N As Long) As String
    EditFolder = mEdit & PathSeparator() & N & PathSeparator()
End Function

Private Function NoPatch(ByVal Why As String) As Long
    Say "ubec: the running program cannot be changed: " & Why
    NoPatch = 4
End Function

#If UBE Then
' The program for -edit has the paths of its modules in it: however they are written now, a patch gets them as they were when it was made.
Private Sub OneSpelling(ByRef InputPath As String, ByRef Library As String)
    Dim was() As String
    InputPath = OnePath(InputPath)
    If Library <> "" Then Library = OnePath(Library)
    mPaths = InputPath & vbLf & Library
    If mPatch = "" Then Exit Sub
    If Not FileExists(EditFolder(0) & "paths.txt") Then Exit Sub
    was = Split(ReadTextFile(EditFolder(0) & "paths.txt") & vbLf, vbLf)
    If PathKey(was(0)) = PathKey(InputPath) Then InputPath = was(0)
    If Library <> "" And was(1) <> "" Then If PathKey(was(1)) = PathKey(Library) Then Library = was(1)
End Sub

' The folder with number N takes the texts that the program has with it.
Private Sub KeepTexts(ByVal N As Long, ByRef LlFiles() As String, ByVal Count As Long, ByVal ResFile As String)
    Dim k As Long
    For k = 0 To Count - 1
        MoveTo LlFiles(k), EditFolder(N) & FileNameOf(LlFiles(k))
    Next
    If ResFile <> "" Then MoveTo ResFile, EditFolder(N) & FileNameOf(ResFile)
End Sub

Private Sub StartFolder(ByVal N As Long)
    MakeFolder mEdit
    RemoveFolder mEdit & PathSeparator() & N
    MakeFolder mEdit & PathSeparator() & N
End Sub

' (on Linux the folder for temporary files may be on another disk)
Private Sub MoveTo(ByVal From As String, ByVal Path As String)
    Dim b() As Byte, n As Long
    On Error Resume Next
    Name From As Path
    If Err.Number = 0 Then Exit Sub
    On Error GoTo 0
    n = ReadBytesFile(From, b)
    WriteBytesFile Path, b, n
End Sub

' Makes the library with the procedures that have changed, and says its name: "patch file", or "patch none".
Private Function BuildPatch(ByVal Work As String, ByRef LlFiles() As String, ByVal Count As Long, ByVal ResFile As String, ByVal Places As String, ByVal Moved As String, _
    ByVal Imports As String, ByVal Shapes As String, ByVal Had As String, ByVal KeptNames As String, ByVal Component As Boolean, ByVal Linux As Boolean) As Long
    Dim a() As String, n As Long, k As Long, names As String, maps As String, why As String, files() As String, made As Long, objs As String, out As String, cmd As String, rc As Long
    Dim b() As Byte, c() As Byte, size As Long, libs As String
    a = Split(mPatch, ",")
    n = UBound(a) + 1
    For k = 0 To Count - 1
        names = names & FileNameOf(LlFiles(k)) & "|"
    Next
    names = names & KeptNames
    For k = 0 To n - 1
        maps = maps & EditFolder(k) & "program.map|"
        If Not FileExists(EditFolder(k) & "program.map") Then BuildPatch = NoPatch("the folder " & EditFolder(k) & " is not of this program"): Exit Function
    Next
    If ResFile <> "" Then
        size = ReadBytesFile(ResFile, b)
        If FileExists(EditFolder(n - 1) & FileNameOf(ResFile)) Then k = ReadBytesFile(EditFolder(n - 1) & FileNameOf(ResFile), c) Else k = 0
        If k = size Then
            For k = 0 To size - 1
                If b(k) <> c(k) Then Exit For
            Next
        Else
            k = -1
        End If
        If k <> size Then BuildPatch = NoPatch(IIf(Component, "what other programs see of it, or its resources, have changed", "its resources have changed")): Exit Function
    End If
    ' (on Linux the type library is a constant of the program)
    For k = 0 To Count - 1
        If FileNameOf(LlFiles(k)) = "typelib.ll" Then
            If ReadTextFile(LlFiles(k)) <> ReadTextFile(EditFolder(n - 1) & "typelib.ll") Then BuildPatch = NoPatch("what other programs see of it, or its resources, have changed"): Exit Function
        End If
    Next
    why = MakePatch(names, Places, Moved, mEdit & PathSeparator(), n - 1, Work & PathSeparator(), maps, mPatch, Linux, Imports, files, made)
    If why <> "" Then BuildPatch = NoPatch(why): Exit Function
    If made = 0 Then
        ' (the lines may have moved)
        WriteTextFile EditFolder(n - 1) & "declares.txt", mDeclares
        Say "patch none"
        Exit Function
    End If
    If Imports <> "" Then
        If Linux Then why = StandIns(Work, Imports, libs) Else why = ImportLibraries(Work, Imports, libs)
        If why <> "" Then BuildPatch = NoPatch(why): Exit Function
    End If
    StartFolder n
    MoveTo Work & PathSeparator() & "places.txt", EditFolder(n) & "places.txt"
    out = EditFolder(n) & IIf(Linux, "patch.so", "patch.dll")
    For k = 0 To made - 1
        objs = objs & vbLf & """" & ObjectOf(files(k)) & """"
    Next
    k = RunClang(IIf(Linux, " --target=x86_64-pc-linux-gnu -c -O2 -fPIC", " --target=x86_64-pc-windows-msvc -c -O2") & " -ffunction-sections -fdata-sections -Wno-override-module", files, made)
    If k >= 0 Then BuildPatch = NoPatch(Failure("clang", mToolRc(k), files(k))): Exit Function
    If Linux Then
        cmd = Work & PathSeparator() & "exports.txt"
        WriteTextFile cmd, "{ global: UbePatch; local: *; };" & vbLf
        cmd = LlvmTool("ld.lld") & " -shared -z now -z noexecstack --hash-style=gnu -s --version-script " & Quote(cmd) & " -Map=" & Quote(EditFolder(n) & "program.map")
    Else
        cmd = LlvmTool("lld-link") & " /nologo /dll /noentry /noimplib /nodefaultlib /opt:noref,noicf /Brepro /map:" & Quote(EditFolder(n) & "program.map")
    End If
    cmd = cmd & IIf(Linux, " -o ", " /out:") & Quote(out) & " " & ListFile(Work, objs) & libs
    rc = RunTool(cmd)
    If rc <> 0 Then BuildPatch = NoPatch(Failure(IIf(Linux, "ld.lld", "lld-link"), rc)): Exit Function
    KeepTexts n, LlFiles, Count, ResFile
    WriteTextFile EditFolder(n) & "shapes.txt", Shapes
    WriteTextFile EditFolder(n) & "made.txt", Had
    WriteTextFile EditFolder(n) & "declares.txt", mDeclares
    Say "patch " & out
End Function
#End If

' ---------------------------------------------------------------- without an operating system

' A raw file: the code, with Main first, then the data, zeros too, all for Address. Or a UEFI program. The whole program is optimized as one
' (LLVM's link-time optimization), so that nothing is left of what the compiler's procedures pass around for errors and threads.
Private Function BuildBare(ByVal Work As String, ByRef LlFiles() As String, ByVal Count As Long, ByVal OutputPath As String, _
    ByVal Efi As Boolean, ByVal Address As String) As Long
    Dim i As Long, objs As String, cmd As String, rc As Long, target As String, gen As CodeGen, script As String, mem(0 To 0) As String
    If Efi Then target = " --target=x86_64-pc-windows-msvc -c -O2 -Wno-override-module" Else target = " --target=x86_64-pc-linux-gnu -c -O2 -fPIE -Wno-override-module"
    For i = 0 To Count - 1
        objs = objs & vbLf & """" & ObjectOf(LlFiles(i)) & """"
    Next
    i = RunClang(target & " -flto", LlFiles, Count)
    If i >= 0 Then Say "ubec: error: " & Failure("clang", mToolRc(i), LlFiles(i)): BuildBare = 2: Exit Function
    Set gen = New CodeGen
    mem(0) = Work & PathSeparator() & "memory.ll"
    WriteTextFile mem(0), gen.BareMemory(Efi)
    objs = objs & vbLf & """" & ObjectOf(mem(0)) & """"
    i = RunClang(target & " -ffunction-sections -fdata-sections", mem, 1)
    If i >= 0 Then Say "ubec: error: " & Failure("clang", mToolRc(i), mem(0)): BuildBare = 2: Exit Function
    If Efi Then
        cmd = LlvmTool("lld-link") & " /nologo /entry:UbeStart /subsystem:efi_application /nodefaultlib /opt:ref /timestamp:0 /out:" & _
            Quote(OutputPath) & " " & ListFile(Work, objs)
        rc = RunTool(cmd)
        If rc <> 0 Then Say "ubec: error: " & Failure("lld-link", rc): BuildBare = 2
        Exit Function
    End If
    If Address = "" Then Address = "0x100000"
    script = Work & PathSeparator() & "image.txt"
    WriteTextFile script, "ENTRY(UbeStart)" & vbLf & "SECTIONS {" & vbLf & "  . = " & Address & ";" & vbLf & _
        "  .image : { *(.text.ube.first) *(.text .text.*) *(.rodata .rodata.*) *(.data .data.*) *(.bss .bss.* COMMON) }" & vbLf & _
        "  /DISCARD/ : { *(.dynamic) *(.dynsym) *(.dynstr) *(.hash) *(.gnu.hash) *(.comment) *(.note .note.*) *(.eh_frame*) }" & vbLf & "}" & vbLf
    ' (position-independent code, so that every 64-bit address will do; -z text: an address that would still have to be filled in is an error)
    cmd = LlvmTool("ld.lld") & " -pie --no-dynamic-linker -z text --gc-sections --oformat=binary -T " & Quote(script) & _
        " -o " & Quote(OutputPath) & " " & ListFile(Work, objs)
    rc = RunTool(cmd)
    If rc <> 0 Then Say "ubec: error: " & Failure("ld.lld", rc): BuildBare = 2
End Function

' ---------------------------------------------------------------- Linux

' Size bytes in LLVM's notation of a text.
Private Function LlvmBytes(ByRef B() As Byte, ByVal Size As Long) As String
    Dim t As TextBuilder, i As Long
    Set t = New TextBuilder
    For i = 0 To Size - 1
        t.Append "\" & Right$("0" & Hex$(B(i)), 2)
    Next
    LlvmBytes = t.ToText()
End Function

' Stand-ins of the system libraries that the program calls (each with the real library's name and the functions used), so that it can be linked on any
' system; the real ones are loaded when it runs. Imports: lines "library|name". Libs: for the linker's command line. "" or what failed.
Private Function StandIns(ByVal Work As String, ByVal Imports As String, ByRef Libs As String) As String
    Dim i As Long, k As Long, p As Long, lines() As String, libNames As String, lib As String, entry As String, names() As String
    Dim stub As String, seen As String, stubLl() As String, stubSo As String, stubs As Long
    lines = Split(Imports, vbLf)
    libNames = "|"
    For i = 0 To UBound(lines)
        p = InStr(lines(i), "|")
        If p > 0 Then
            lib = Left$(lines(i), p - 1)
            If InStr(libNames, "|" & lib & "|") = 0 Then libNames = libNames & lib & "|"
        End If
    Next
    names = Split(Mid$(libNames, 2), "|")
    ReDim stubLl(0 To UBound(names))
    MakeFolder Work & PathSeparator() & "stub"
    For k = 0 To UBound(names)
        If names(k) <> "" Then
            stub = "target triple = ""x86_64-pc-linux-gnu""" & vbLf
            seen = "|"
            For i = 0 To UBound(lines)
                p = InStr(lines(i), "|")
                If p > 0 Then
                    lib = Left$(lines(i), p - 1)
                    entry = Mid$(lines(i), p + 1)
                    If lib = names(k) And InStr(seen, "|" & entry & "|") = 0 Then
                        stub = stub & "define void @""" & entry & """() {" & vbLf & "  ret void" & vbLf & "}" & vbLf
                        seen = seen & entry & "|"
                    End If
                End If
            Next
            stubLl(stubs) = Work & PathSeparator() & "stub-" & names(k) & ".ll"
            WriteTextFile stubLl(stubs), stub
            names(stubs) = names(k)                    ' (the names without the empty ones)
            stubs = stubs + 1
        End If
    Next
    i = RunClang(" --target=x86_64-pc-linux-gnu -c -fPIC -Wno-override-module", stubLl, stubs)
    If i >= 0 Then StandIns = Failure("clang", mToolRc(i), "the stand-in for " & names(i)): Exit Function
    StartTools stubs
    For k = 0 To stubs - 1
        stubSo = Work & PathSeparator() & "stub" & PathSeparator() & names(k)
        mToolCmd(k) = LlvmTool("ld.lld") & " -shared -soname " & names(k) & " -o " & Quote(stubSo) & " " & Quote(ObjectOf(stubLl(k)))
        Libs = Libs & " " & Quote(stubSo)
    Next
    i = RunTools(stubs)
    If i >= 0 Then StandIns = Failure("ld.lld", mToolRc(i), "the stand-in for " & names(i))
End Function

Private Function BuildLinux(ByVal Work As String, ByRef LlFiles() As String, ByVal Count As Long, _
    ByVal Imports As String, ByVal OutputPath As String, ByVal IsLib As Boolean) As Long
    Dim i As Long, objs As String, cmd As String, rc As Long, libs As String, stub As String
    If Not IsLib Then Imports = Imports & "libc.so.6|__libc_start_main" & vbLf
    cmd = StandIns(Work, Imports & "libc.so.6|memmove" & vbLf & "libc.so.6|memcpy" & vbLf & "libc.so.6|memset" & vbLf, libs)
    If cmd <> "" Then Say "ubec: error: " & cmd: BuildLinux = 2: Exit Function
    ' compile each module
    For i = 0 To Count - 1
        objs = objs & vbLf & """" & ObjectOf(LlFiles(i)) & """"
    Next
    i = RunClang(" --target=x86_64-pc-linux-gnu -c -O2 -fPIE -ffunction-sections -fdata-sections -Wno-override-module", LlFiles, Count)
    If i >= 0 Then Say "ubec: error: " & Failure("clang", mToolRc(i), LlFiles(i)): BuildLinux = 2: Exit Function
    ' link
    If IsLib Then
        ' (nodelete: it stays in memory once it was loaded, as its threads and the ends of the program's threads run code of it)
        stub = Work & PathSeparator() & "exports.txt"
        WriteTextFile stub, "{ global: DllGetClassObject; DllCanUnloadNow; UbeClassId; UbeLeave; UbeShare; UbeTypeLibrary; local: *; };" & vbLf
        cmd = LlvmTool("ld.lld") & " -shared -z nodelete -soname " & Quote(FileNameOf(OutputPath)) & " --version-script " & Quote(stub)
    Else
        cmd = LlvmTool("ld.lld") & " -pie -e _start --dynamic-linker /lib64/ld-linux-x86-64.so.2"
    End If
    If mEdit <> "" Then cmd = cmd & " -Map=" & Quote(EditFolder(0) & "program.map")
    cmd = cmd & " --hash-style=gnu -s --gc-sections -z now -z relro -z noexecstack" & _
        " -o " & Quote(OutputPath) & " " & ListFile(Work, objs) & libs
    rc = RunTool(cmd)
    If rc <> 0 Then Say "ubec: error: " & Failure("ld.lld", rc): BuildLinux = 2: Exit Function
End Function
