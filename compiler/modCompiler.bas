Attribute VB_Name = "modCompiler"
'Compiles a source file, or a project of several modules, into a program: read, decode, tokens, tree,
'checks, LLVM IR, program. Each module is its own unit; the units only meet where one module's declarations
'are copied into the others, in the project's order. The library's modules (std-lib\UBECore.vbp, then its
'part for the program's system, std-lib\win-lib\UBEWin.vbp for Windows, std-lib\lin-lib\UBELin.vbp for Linux)
'follow the program's in every program; they see each other, and the program sees them, but they never see the
'program.
Option Explicit

Private Const NO_MAIN As String = "The program has no Sub Main() or Function Main() As Long to start in."

'Compiles SourcePath (a .bas, or a .UBE or .vbp project) into the program OutputPath for a system (Target: a
'TARGET_ value, modBuild), writes the messages and returns the exit code. WholeLibrary: every procedure of the
'library goes into the program, not only those it calls (modEmit: EmitProgram). Defines: the command line's -d constants of
'conditional compilation (modConditional, ReadGivenConstants), which take the place of the project's of their names in
'the program's modules.
Public Function CompileProgram(ByVal SourcePath As String, ByVal OutputPath As String, ByVal Target As Long, ByVal WholeLibrary As Boolean, ByVal Defines As String) As Long
  Dim Project As SourceUnit
  Dim Library As SourceUnit
  Dim Modules() As ProjectModule
  Dim LibraryModules() As ProjectModule
  Dim Platform As SourceUnit
  Dim PlatformModules() As ProjectModule
  Dim PlatformCount As Long
  Dim ModuleCount As Long
  Dim LibraryCount As Long
  Dim Count As Long
  Dim Units() As SourceUnit
  Dim Index As Long
  Dim Other As Long
  Dim MainUnit As Long
  Dim MainNode As Long
  Dim Node As Long
  Dim UsesDivide As Boolean
  Dim UsesMemory As Boolean
  Dim IRParts() As String
  Dim Problem As String
  Dim LibraryPath As String
  Dim Looked As String
  Dim Result As Long
  Dim Last As Long
  Dim Token As Long
  Dim Reason As String
  Dim ContextSize As Long
  Dim ProjectTitle As String

  'Which modules make the program.
  If IsProjectPath(SourcePath) Then
    Project.Path = SourcePath
    Result = ReadUnitText(Project, "source file")
    If (Result <> 0) Then
      CompileProgram = Result
      Exit Function
    End If
    ModuleCount = ReadProject(Project, Modules)
    If HasError(Project) Then
      CompileProgram = Rejected(Project)
      Exit Function
    End If
  Else
    ModuleCount = 1
    ReDim Modules(1 To 1) As ProjectModule
    Modules(1).Path = SourcePath
    Modules(1).Name = FileTitle(SourcePath)
  End If

  'The library's modules (LANGUAGE.md, "A minimal compiler"): they follow the program's.
  LibraryPath = HostFindLibrary(Looked)
  If (Len(LibraryPath) = 0) Then
    Problem = ""
    Problem = "The library was not found. UBE needs its library folder, std-lib with UBECore.vbp in it, in the compiler's own folder or one folder up; it looked for " & Looked & "."
    WriteErrorLine Problem
    CompileProgram = EXIT_CANNOT_RUN
    Exit Function
  End If
  Library.Path = LibraryPath
  Result = ReadUnitText(Library, "library file")
  If (Result <> 0) Then
    CompileProgram = Result
    Exit Function
  End If
  If Not HasError(Library) Then LibraryCount = ReadProject(Library, LibraryModules)
  If HasError(Library) Then
    CompileProgram = LibraryRejected(Library)
    Exit Function
  End If
  'Then the library's part for the program's system (std-lib\win-lib\UBEWin.vbp for Windows); its modules follow.
  Platform.Path = HostPlatformLibrary(LibraryPath, TargetLibraryFolder(Target), TargetLibraryProject(Target))
  Result = ReadUnitText(Platform, "library file")
  If (Result <> 0) Then
    CompileProgram = Result
    Exit Function
  End If
  If Not HasError(Platform) Then PlatformCount = ReadProject(Platform, PlatformModules)
  If HasError(Platform) Then
    CompileProgram = LibraryRejected(Platform)
    Exit Function
  End If

  'Each module: read, decode, tokens, tree; its name; no two of one name among the program's, nor among the
  'library's (a program's module may have the name of one of the library's: it wins).
  Count = (ModuleCount + LibraryCount + PlatformCount)
  ReDim Units(1 To Count) As SourceUnit
  For Index = 1 To Count
    Units(Index).FirstLibrary = (ModuleCount + 1)
    Units(Index).Target = Target
  Next Index
  'The program's name (its project's Name=, else the file's name) may stand in front of the program's names, as
  'VB6's project name does (RF.Program.Total, RF.Kid); not when a module has it (Program.UBE with a module Program).
  ProjectTitle = Project.ProjectName
  If (Len(ProjectTitle) = 0) Then ProjectTitle = FileTitle(SourcePath)
  If (NamesModule(ProjectTitle, Modules, ModuleCount) Or NamesModule(ProjectTitle, LibraryModules, LibraryCount) Or _
      NamesModule(ProjectTitle, PlatformModules, PlatformCount)) Then ProjectTitle = ""
  Result = LoadModules(Units, 1, Modules, ModuleCount, Project, ProjectTitle, MergedGivenConstants(Project.ConditionalConstants, Defines))
  If (Result = 0) Then Result = LoadModules(Units, (ModuleCount + 1), LibraryModules, LibraryCount, Library, "", Library.ConditionalConstants)
  If (Result = 0) Then Result = LoadModules(Units, (ModuleCount + LibraryCount + 1), PlatformModules, PlatformCount, Platform, "", Platform.ConditionalConstants)
  If (Result = 0) Then
    'A module of the library's part for this system needs a name no other module of the library has.
    For Index = 1 To PlatformCount
      For Other = (ModuleCount + 1) To (ModuleCount + LibraryCount)
        If (FoldName(Units(ModuleCount + LibraryCount + Index).ModuleName) = FoldName(Units(Other).ModuleName)) Then
          SetError Platform, "The library already has a module called " & Units(Other).ModuleName & " (in " & Library.Path & _
            "); each module needs a name of its own.", PlatformModules(Index).Line, PlatformModules(Index).Column
          Result = ListRejected(Platform, (ModuleCount + LibraryCount + 1))
          Exit For
        End If
      Next Other
      If (Result <> 0) Then Exit For
    Next Index
  End If
  If (Result <> 0) Then
    CompileProgram = Result
    Exit Function
  End If

  'Option Console (owner, 2026-12-15): makes a program of a single .bas file a console program; in a project
  '(the library is one) Console=Yes does that, and Option Console is refused.
  For Index = 1 To Count
    If (Units(Index).ConsoleToken <> 0) Then
      If (IsProjectPath(SourcePath) Or (Index > ModuleCount)) Then
        SetErrorAt Units(Index), Units(Index).ConsoleToken, "Option Console works only in a program of a single .bas file; in a project, Console=Yes in the project file makes a console program."
        CompileProgram = Rejected(Units(Index))
        Exit Function
      End If
      Project.IsConsole = True
    End If
  Next Index

  'The objects of the classes that have one under their own name (VB_PredeclaredId), in hidden modules: the
  'program's after the program's modules, the library's after the library's.
  Index = AddPredeclaredObjects(Units, 1, ModuleCount, Count)
  If (Index = 0) Then
    Last = Count
    Index = AddPredeclaredObjects(Units, (ModuleCount + 1), Last, Count)
  End If
  For Other = 1 To Count
    Units(Other).FirstLibrary = (ModuleCount + 1)
    Units(Other).Target = Target
  Next Other
  If (Index <> 0) Then
    CompileProgram = Rejected(Units(Index))
    Exit Function
  End If

  'The hidden procedures through which an object's members are found by name (late binding, modLate).
  Index = AddLateProcedures(Units, Count)
  If (Index <> 0) Then
    CompileProgram = Rejected(Units(Index))
    Exit Function
  End If

  'What a class may declare (VB6's rules for class modules).
  For Index = 1 To Count
    If Not CheckClassRules(Units(Index)) Then
      CompileProgram = Rejected(Units(Index))
      Exit Function
    End If
  Next Index

  'The names each module of the program writes, before any copy adds others (CopyDeclarations).
  CollectUsedNames Units, Count

  'The Enums of every module, which any module's Types and declarations may use as a type (Long).
  For Index = 1 To Count
    For Other = 1 To Count
      If CanSee(Units(Index), Other) Then CopyEnums Units(Index), Units(Other)
    Next Other
  Next Index

  'The classes, which every module that sees them (each class too) may use as a type, also in its Types: the
  'program's first, so one of the program's wins over the library's of that name; the library never sees the
  'program's.
  For Index = 1 To Count
    For Other = 1 To Count
      If Units(Other).IsClass And SeesClass(Units(Index), Other) Then CopyClass Units(Index), Units(Other)
    Next Other
  Next Index

  'The user-defined types of every module, which any module's declarations may use.
  For Index = 1 To Count
    If Not CheckTypes(Units(Index)) Then
      CompileProgram = Rejected(Units(Index))
      Exit Function
    End If
  Next Index
  For Index = 1 To Count
    For Other = 1 To Count
      If CanSee(Units(Index), Other) Then CopyTypes Units(Index), Units(Other)
    Next Other
  Next Index
  'Members whose type is a Type of another module, now that every module has a copy of it; then the copies
  'of those members; then no record may contain itself through them.
  For Index = 1 To Count
    If Not ResolveForeignMembers(Units(Index)) Then
      CompileProgram = Rejected(Units(Index))
      Exit Function
    End If
  Next Index
  For Index = 1 To Count
    For Other = 1 To Count
      If CanSee(Units(Index), Other) Then ResolveForeignCopies Units(Index), Units(Other)
    Next Other
  Next Index
  Index = CheckRecordCycles(Units, Count)
  If (Index <> 0) Then
    CompileProgram = Rejected(Units(Index))
    Exit Function
  End If
  For Index = 1 To Count
    If Not ResolveVariantMembers(Units(Index)) Then
      CompileProgram = Rejected(Units(Index))
      Exit Function
    End If
  Next Index

  'What each module shows the others; then the one Main, among the program's modules.
  For Index = 1 To Count
    If Not CheckDeclarations(Units(Index)) Then
      CompileProgram = Rejected(Units(Index))
      Exit Function
    End If
  Next Index
  For Index = 1 To Count
    If Not CheckClassFields(Units(Index)) Then
      CompileProgram = Rejected(Units(Index))
      Exit Function
    End If
  Next Index
  For Index = 1 To ModuleCount
    Node = FindMain(Units(Index))
    If (Node <> 0) Then
      If (MainUnit <> 0) Then
        SetErrorAt Units(Index), Units(Index).Nodes(Node).Extra, "There is already a Main in " & Units(MainUnit).ModuleName & " (line " & _
          CStr(Units(MainUnit).Tokens(Units(MainUnit).Nodes(MainNode).Extra).Line) & "); a program has only one Main (VB6: Ambiguous name detected)."
        CompileProgram = Rejected(Units(Index))
        Exit Function
      End If
      MainUnit = Index
      MainNode = Node
    End If
  Next Index
  If (MainUnit = 0) Then
    If (Len(Project.Path) > 0) Then
      SetError Project, NO_MAIN, 0, 0
      CompileProgram = Rejected(Project)
    Else
      SetError Units(1), NO_MAIN, 0, 0
      CompileProgram = Rejected(Units(1))
    End If
    Exit Function
  End If

  'Every module gets the declarations of the modules it sees, then its procedures are checked. A class's
  'members are no names of their own elsewhere: they are reached through its objects.
  For Index = 1 To Count
    For Other = 1 To Count
      If CanSee(Units(Index), Other) And Not Units(Other).IsClass Then CopyDeclarations Units(Index), Units(Other)
    Next Other
  Next Index
  For Index = 1 To Count
    For Other = 1 To Count
      If Units(Other).IsClass And SeesClass(Units(Index), Other) Then CopyClassMembers Units(Index), Units(Other)
    Next Other
  Next Index

  'The values of the modules' constants (they may use each other's).
  Index = EvaluateAllConstants(Units, Count)
  If (Index <> 0) Then
    CompileProgram = Rejected(Units(Index))
    Exit Function
  End If
  'The places of the classes' fields, which may be arrays and records sized by those constants.
  LayoutClasses Units, Count
  'The defaults of Optional parameters, which may use those constants.
  Index = EvaluateDefaults(Units, Count)
  If (Index <> 0) Then
    CompileProgram = Rejected(Units(Index))
    Exit Function
  End If

  For Index = 1 To Count
    If Not CheckModule(Units(Index)) Then
      CompileProgram = Rejected(Units(Index))
      Exit Function
    End If
  Next Index
  'The places of the Static variables of the classes' procedures, now that their types are known.
  LayoutClassStatics Units, Count
  'The places of the PerThread variables in each thread's context (T43), and the context's size.
  ContextSize = LayoutPerThread(Units, Count)

  'The IR: every procedure of the program, and of the library those it calls (EmitProgram), whose statements
  'are read and checked then.
  'The IR stays in four pieces and the strings' data after them (TakeStringData), never joined: each joined copy of a
  'long program's IR costs as much again (the 32-bit seed ran out of its 2 GB with 2000 Functions, 2026-12-16;
  'HostWriteTextParts writes them).
  ReDim IRParts(1 To 4) As String
  'The program's name, Err.Source of its errors (owner, 2026-12-18): Name= of its project, else the name of its
  'project or source file without the extension.
  If (Len(Project.ProjectName) > 0) Then
    SetProgramName Project.ProjectName
  Else
    SetProgramName FileTitle(SourcePath)
  End If
  'Whether it is a windowed program, which alone may show the message of an error that ends it in a box.
  SetProgramWindowed ((Target <> TARGET_LINUX) And Not Project.IsConsole)
  IRParts(2) = EmitProgram(Units, Count, (ModuleCount + 1), Target, WholeLibrary, UsesDivide, UsesMemory)
  Index = EmitFailedUnit()
  If (Index = EMIT_FAULT) Then
    'A run-time error of the compiler while it wrote the IR (without memory: the memory message, exit code 2), no error
    'of the program's source.
    'A message that got no memory is "" (NoteEmitFault's Resume Next skipped its statement): the host's fixed line then.
    Result = EmitFault(Problem)
    If (Result = EXIT_INTERNAL_ERROR) Then WriteMessageLine Problem Else WriteErrorLine Problem
    CompileProgram = Result
    Exit Function
  ElseIf (Index <> 0) Then
    'An error at a copy of another module's String constant goes to the constant's own module (modEmit).
    Index = PlaceStringFault(Units, Count, Index)
    CompileProgram = Rejected(Units(Index))
    Exit Function
  End If
  For Index = 1 To Count
    If Not NoneIsEmpty(Units(Index)) Then
      Problem = ""
      Problem = "something was stored into node 0 of " & Units(Index).ModuleName & "."
      WriteInternalErrorLine Problem
      CompileProgram = EXIT_INTERNAL_ERROR
      Exit Function
    End If
  Next Index
  'The strings' data after the rest, in pieces of their own (modEmit: AddStringData).
  Result = TakeStringData(IRParts, Units, Problem)
  If (Result <> 0) Then
    If (Result = EXIT_INTERNAL_ERROR) Then WriteMessageLine Problem Else WriteErrorLine Problem
    CompileProgram = Result
    Exit Function
  End If
  IRParts(1) = EmitShared(UsesDivide)
  IRParts(3) = vbLf & EmitProgramEnd() & vbLf & EmitThreadEnd() & vbLf
  IRParts(4) = StartupIR(Target, (Units(MainUnit).Nodes(MainNode).Kind = NODE_FUNCTION), UsesMemory, ContextSize)
  Result = MakeProgram(Target, IRParts, OutputPath, Project.IsConsole, Problem)
  'Nothing of this program's long String constants is kept, also when MakeProgram stopped before writing them.
  ClearStreamedStrings
  If (Result = EXIT_INTERNAL_ERROR) Then
    'An instruction of an Asm block that the assembler refuses: its line (modAsm, AsmErrorPlace).
    If AsmErrorPlace(Problem, Index, Token, Reason) Then
      If ((Index >= 1) And (Index <= Count)) Then
        If ((Token >= 1) And (Token <= Units(Index).TokenCount)) Then
          If (Units(Index).Tokens(Token).Kind = TOKEN_ASM_LINE) Then
            SetErrorAt Units(Index), Token, "The assembler refuses this instruction: " & Reason & "."
            CompileProgram = Rejected(Units(Index))
            Exit Function
          End If
        End If
      End If
    End If
  End If
  If (Result = EXIT_INTERNAL_ERROR) Then
    WriteInternalErrorLine Problem
  ElseIf (Result <> 0) Then
    WriteErrorLine Problem
  End If
  CompileProgram = Result
End Function

'Reads, decodes, scans and parses the modules Modules(1 To Count) into Units(First ...), and names them. List
'is the project file that names them (its Path is "" for a single source file given on the command line).
'Two modules of one name among them are refused. ProjectTitle is the program's name when it may stand in front
'of names (the program's modules), else "": all modules are scanned before any is parsed, and it is dropped
'there (DropProjectName). Given: the constants of conditional compilation the modules see (SourceUnit.ConditionalConstants).
'Returns 0, or the exit code after writing the message.
Private Function LoadModules(Units() As SourceUnit, ByVal First As Long, Modules() As ProjectModule, ByVal Count As Long, List As SourceUnit, ByVal ProjectTitle As String, ByVal Given As String) As Long
  Dim Index As Long
  Dim Other As Long
  Dim Unit As Long
  Dim What As String
  Dim Dropped As Boolean

  If (Len(List.Path) = 0) Then
    What = "source file"
  ElseIf (First = 1) Then
    What = "module file"
  Else
    What = "library file"
  End If
  If (Len(ProjectTitle) > 0) Then
    For Index = 1 To Count
      LoadModules = ScanModule(Units, First, Index, Modules, List, What, Given)
      If (LoadModules <> 0) Then Exit Function
    Next Index
    Dropped = DropProjectName(Units, First, Count, ProjectTitle)
  End If
  For Index = 1 To Count
    Unit = ((First + Index) - 1)
    If (Len(ProjectTitle) = 0) Then
      LoadModules = ScanModule(Units, First, Index, Modules, List, What, Given)
      If (LoadModules <> 0) Then Exit Function
    End If
    If Not HasError(Units(Unit)) Then ParseModule Units(Unit)
    If HasError(Units(Unit)) Then
      LoadModules = Rejected(Units(Unit))
      Exit Function
    End If
    Units(Unit).ModuleName = AttributeName(Units(Unit))
    Units(Unit).ModuleNamedBy = "attribute"
    If (Len(Units(Unit).ModuleName) = 0) Then
      Units(Unit).ModuleName = Modules(Index).Name
      If (Len(List.Path) = 0) Then Units(Unit).ModuleNamedBy = "file" Else Units(Unit).ModuleNamedBy = "project"
    End If
    For Other = 1 To (Index - 1)
      If (FoldName(Units((First + Other) - 1).ModuleName) = FoldName(Units(Unit).ModuleName)) Then
        SetError List, "There is already a module called " & Units(Unit).ModuleName & " (line " & CStr(Modules(Other).Line) & _
          "); each module needs a name of its own (VB6: Name conflicts with existing module).", Modules(Index).Line, Modules(Index).Column
        LoadModules = ListRejected(List, First)
        Exit Function
      End If
    Next Other
    If Dropped Then
      'A module (or class) named in its file like the program: then the name in front is not the program's alone.
      If (FoldName(Units(Unit).ModuleName) = FoldName(ProjectTitle)) Then
        SetError List, "The module " & Units(Unit).ModuleName & " has the program's name, which the program also writes in front of names (" & _
          ProjectTitle & ".<name>); give the module or the program another name (VB6: Name conflicts with existing module, project, or object library).", _
          Modules(Index).Line, Modules(Index).Column
        LoadModules = ListRejected(List, First)
        Exit Function
      End If
    End If
  Next Index
End Function

'Reads, decodes and scans module Index of Modules into Units(First + Index - 1), which sees the constants Given of
'conditional compilation. Returns 0, or the exit code after writing the message (a scan error is recorded in the unit and
'found by the caller).
Private Function ScanModule(Units() As SourceUnit, ByVal First As Long, ByVal Index As Long, Modules() As ProjectModule, List As SourceUnit, ByVal What As String, ByVal Given As String) As Long
  Dim Unit As Long
  Dim Problem As String

  Unit = ((First + Index) - 1)
  Units(Unit).Path = Modules(Index).Path
  Units(Unit).Index = Unit
  Units(Unit).IsClass = Modules(Index).IsClass
  If (Len(List.Path) > 0) Then
    Problem = ModuleFileProblem(Modules(Index).Path)
    If (Len(Problem) > 0) Then
      SetError List, Problem, Modules(Index).Line, Modules(Index).Column
      ScanModule = ListRejected(List, First)
      Exit Function
    End If
  End If
  ScanModule = ReadUnitText(Units(Unit), What)
  If (ScanModule <> 0) Then Exit Function
  Units(Unit).ConditionalConstants = Given
  If Not HasError(Units(Unit)) Then ScanTokens Units(Unit)
End Function

'Tells whether one of Modules(1 To Count) has the name Title (case ignored).
Private Function NamesModule(ByVal Title As String, Modules() As ProjectModule, ByVal Count As Long) As Boolean
  Dim Index As Long

  For Index = 1 To Count
    If (FoldName(Modules(Index).Name) = FoldName(Title)) Then
      NamesModule = True
      Exit Function
    End If
  Next Index
End Function

'Drops the program's name (Title) and its dot where it stands in front of a name in the scanned modules
'Units(First To First + Count - 1): RF.Program.Total becomes Program.Total, RF.Kid Kid (VB6, measured
'2026-12-18: the project's name may stand in front of any module, class, Type, Enum, variable, constant or
'procedure of the project, in any case). Only when every one of its uses in them is that: a name the program
'declares or uses alone (Dim RF, RF = 3, X.RF, RF%) keeps every use as written, and RF.X is then RF's member.
'Returns whether any was dropped.
Private Function DropProjectName(Units() As SourceUnit, ByVal First As Long, ByVal Count As Long, ByVal Title As String) As Boolean
  Dim Folded As String
  Dim Unit As Long
  Dim Token As Long
  Dim Kept As Long
  Dim Found As Long

  Folded = FoldName(Title)
  For Unit = First To ((First + Count) - 1)
    For Token = 1 To Units(Unit).TokenCount
      If IsTitleToken(Units(Unit), Token, Folded) Then
        If Not IsTitleInFront(Units(Unit), Token) Then Exit Function
        Found = (Found + 1)
      End If
    Next Token
  Next Unit
  If (Found = 0) Then Exit Function
  For Unit = First To ((First + Count) - 1)
    Kept = 0
    Token = 1
    Do While (Token <= Units(Unit).TokenCount)
      If IsTitleToken(Units(Unit), Token, Folded) Then
        Token = (Token + 2)
      Else
        Kept = (Kept + 1)
        If (Kept < Token) Then Units(Unit).Tokens(Kept) = Units(Unit).Tokens(Token)
        Token = (Token + 1)
      End If
    Loop
    Units(Unit).TokenCount = Kept
    If (Units(Unit).FoldedRoom > 0) Then StartFoldedNames Units(Unit)
  Next Unit
  DropProjectName = True
End Function

'Tells whether a token is a name written as Folded (not in brackets; a type character on it still counts, so
'that RF% keeps the name from being dropped).
Private Function IsTitleToken(Unit As SourceUnit, ByVal Token As Long, ByVal Folded As String) As Boolean
  If (Unit.Tokens(Token).Kind <> TOKEN_NAME) Then Exit Function
  If Unit.Tokens(Token).Bracketed Then Exit Function
  If (Unit.Tokens(Token).Length <> Len(Folded)) Then Exit Function
  IsTitleToken = (FoldName(TokenText(Unit, Token)) = Folded)
End Function

'Tells whether the name at Token stands in front of another name as the program's name: no type character, not
'after a dot, and a dot touching it and a name touching the dot after it.
Private Function IsTitleInFront(Unit As SourceUnit, ByVal Token As Long) As Boolean
  If (Unit.Tokens(Token).TypeCharacter <> 0) Then Exit Function
  If (Token > 1) Then
    If SymbolIs(Unit, (Token - 1), ".") Then Exit Function
  End If
  If ((Token + 2) > Unit.TokenCount) Then Exit Function
  If Not SymbolIs(Unit, (Token + 1), ".") Then Exit Function
  If (Unit.Tokens(Token + 2).Kind <> TOKEN_NAME) Then Exit Function
  If (Unit.Tokens(Token + 1).Start <> TokenSourceEnd(Unit, Token)) Then Exit Function
  IsTitleInFront = (TokenSourceStart(Unit, (Token + 2)) = (Unit.Tokens(Token + 1).Start + 1))
End Function

'Gives each class among Units(First To Last) with Attribute VB_PredeclaredId = True its object under the class's
'own name, as VB6 does: a hidden module, after Last, that holds Public <class> As New <class> (VB6, measured
'2026-12-12: made at its first use, also by Is Nothing; Set <class> = Nothing ends it and the next use makes a
'new one; Set <class> = K stores another). The units after Last move up to make room; Last and Count grow (the
'caller sets FirstLibrary again). Returns 0, or the number of a unit whose parse failed (its error is recorded).
Private Function AddPredeclaredObjects(Units() As SourceUnit, ByVal First As Long, ByRef Last As Long, ByRef Count As Long) As Long
  Dim Classes() As Long
  Dim Blank As SourceUnit
  Dim Added As Long
  Dim Index As Long
  Dim Unit As Long
  Dim Name As String
  Dim Text As String

  If (Last < First) Then Exit Function
  ReDim Classes(First To Last) As Long
  For Index = First To Last
    If Units(Index).IsClass Then
      If HasTrueAttribute(Units(Index), "vb_predeclaredid") Then
        Classes(First + Added) = Index
        Added = (Added + 1)
      End If
    End If
  Next Index
  If (Added = 0) Then Exit Function
  ReDim Preserve Units(1 To (Count + Added)) As SourceUnit
  For Index = Count To (Last + 1) Step -1
    Units(Index + Added) = Units(Index)
    Units(Index + Added).Index = (Index + Added)
  Next Index
  For Index = 1 To Added
    Unit = (Last + Index)
    Units(Unit) = Blank
    Units(Unit).Path = Units(Classes((First + Index) - 1)).Path
    Units(Unit).Index = Unit
    Units(Unit).HoldsObject = True
    Name = Units(Classes((First + Index) - 1)).ModuleName
    Units(Unit).ModuleName = Name & " object"
    Text = "Option Explicit" & vbCrLf & "Public " & Name & " As New " & Name & vbCrLf
    ParseText Units(Unit), Text
    If HasError(Units(Unit)) Then
      AddPredeclaredObjects = Unit
      Exit Function
    End If
  Next Index
  Last = (Last + Added)
  Count = (Count + Added)
End Function

'Tells whether a unit sees the class in the unit numbered Other: the program sees its own classes and the
'library's, the library only its own.
Private Function SeesClass(Unit As SourceUnit, ByVal Other As Long) As Boolean
  SeesClass = ((Unit.Index < Unit.FirstLibrary) Or (Other >= Unit.FirstLibrary))
End Function

'Gives an empty unit Text as its source, and scans and parses it.
Private Sub ParseText(Unit As SourceUnit, ByVal Text As String)
  Dim Points() As Long
  Dim Length As Long
  Dim Position As Long

  Length = TextToCodePoints(Text, Points)
  ReDim Unit.Text(0 To (Length - 1)) As Long
  For Position = 0 To (Length - 1)
    Unit.Text(Position) = Points(Position)
  Next Position
  Unit.TextLength = Length
  ScanTokens Unit
  If Not HasError(Unit) Then ParseModule Unit
End Sub

'Tells whether a module has Attribute <Folded name> = True.
Private Function HasTrueAttribute(Unit As SourceUnit, ByVal Folded As String) As Boolean
  Dim Node As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_ATTRIBUTE) Then
      If (TokenIs(Unit, Unit.Nodes(Node).Extra, Folded) And (Unit.Nodes(Node).Flags <> 0)) Then
        HasTrueAttribute = TokenIs(Unit, Unit.Nodes(Node).Flags, "true")
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Tells whether a unit sees the declarations of the unit numbered Other: every other module of the program
'and of the library, except that the library's modules never see the program's.
Private Function CanSee(Unit As SourceUnit, ByVal Other As Long) As Boolean
  If (Other = Unit.Index) Then Exit Function
  If (Unit.Index >= Unit.FirstLibrary) Then
    CanSee = (Other >= Unit.FirstLibrary)
  Else
    CanSee = True
  End If
End Function

'Reads and decodes a unit's file. A file that cannot be read gives a message that calls it What ("source
'file", "module file" or "library file") and EXIT_CANNOT_RUN. Returns 0, or the exit code after writing the
'message. A decoding error is left in the unit.
Private Function ReadUnitText(Unit As SourceUnit, ByVal What As String) As Long
  Dim Bytes() As Byte
  Dim Count As Long
  Dim ErrorCode As Long
  Dim Problem As String

  ErrorCode = HostReadFile(Unit.Path, Bytes, Count)
  If (ErrorCode <> 0) Then
    Problem = "The " & What & " """ & Unit.Path & """ cannot be read: " & HostErrorText(ErrorCode)
    WriteErrorLine Problem
    ReadUnitText = EXIT_CANNOT_RUN
    Exit Function
  End If
  DecodeSource Unit, Bytes, Count
End Function

'Returns why a project's module file cannot be read, or "" when it is a file.
Private Function ModuleFileProblem(ByVal Path As String) As String
  Select Case HostPathKind(Path)
    Case PATH_MISSING
      ModuleFileProblem = "The module file """ & Path & """ does not exist."
    Case PATH_FOLDER
      ModuleFileProblem = "The module """ & Path & """ is a folder, not a file."
  End Select
End Function

'Returns the module's Attribute VB_Name (VB6: it wins over the project's name, measured 2026-12-08), or "". Of
'two or more, the last counts (VB6, measured 2026-12-15).
Private Function AttributeName(Unit As SourceUnit) As String
  Dim Node As Long
  Dim Text As String

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_ATTRIBUTE) Then
      If (TokenIs(Unit, Unit.Nodes(Node).Extra, "vb_name") And (Unit.Nodes(Node).Flags <> 0)) Then
        If (Unit.Tokens(Unit.Nodes(Node).Flags).Kind = TOKEN_STRING) Then
          Text = TokenText(Unit, Unit.Nodes(Node).Flags)
          If (Len(Text) >= 2) Then AttributeName = Mid$(Text, 2, (Len(Text) - 2))
        End If
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Returns a file's name without its folder and extension: the name of a module that has none of its own.
Private Function FileTitle(ByVal Path As String) As String
  Dim Index As Long

  For Index = Len(Path) To 1 Step -1
    If ((Mid$(Path, Index, 1) = "\") Or (Mid$(Path, Index, 1) = "/")) Then Exit For
  Next Index
  FileTitle = Mid$(Path, (Index + 1))
  For Index = Len(FileTitle) To 1 Step -1
    If (Mid$(FileTitle, Index, 1) = ".") Then
      FileTitle = Left$(FileTitle, (Index - 1))
      Exit For
    End If
  Next Index
End Function

'Writes a unit's error and returns the exit code: a rejected source, or for a module of the library one that
'cannot run (the library is part of UBE, not of the program). When something was stored into node 0 of the unit
'(NoneIsEmpty), the error may be a result of that: an internal error is reported after it.
Private Function Rejected(Unit As SourceUnit) As Long
  Dim Line As String

  If Not NoneIsEmpty(Unit) Then
    Line = ErrorMessage(Unit)
    WriteMessageLine Line
    Line = ""
    Line = "something was stored into node 0 of " & Unit.ModuleName & "; the message above may be wrong."
    WriteInternalErrorLine Line
    Rejected = EXIT_INTERNAL_ERROR
    Exit Function
  End If
  If (Unit.FirstLibrary > 0) Then
    If (Unit.Index >= Unit.FirstLibrary) Then
      Rejected = LibraryRejected(Unit)
      Exit Function
    End If
  End If
  Line = ErrorMessage(Unit)
  WriteMessageLine Line
  Rejected = EXIT_SOURCE_REJECTED
End Function

'Writes the error of the library's project file or one of its modules and returns EXIT_CANNOT_RUN.
Private Function LibraryRejected(Unit As SourceUnit) As Long
  Dim Text As String
  Dim Line As String

  Text = ErrorMessage(Unit)
  If (Len(Text) > 0) Then Line = Text & " (in UBE's library)"
  WriteMessageLine Line
  LibraryRejected = EXIT_CANNOT_RUN
End Function

'Writes the error recorded in a list of modules: the program's project file, or the library's (its modules
'start at First > 1).
Private Function ListRejected(List As SourceUnit, ByVal First As Long) As Long
  If (First = 1) Then ListRejected = Rejected(List) Else ListRejected = LibraryRejected(List)
End Function
