Attribute VB_Name = "modProject"
'Reads a project file (.UBE, VB6's .vbp form): which modules make the program. Portable: the file is read
'and decoded by the caller, like a source file, so its text follows the same rules.
Option Explicit

'One module of a project: its name in the project, its file, and where its line is (for messages).
Public Type ProjectModule
  Name As String
  Path As String       'the file as the project names it, joined to the project's folder
  Line As Long
  Column As Long       'where the file's name starts on its line
  IsClass As Boolean   'a class module (Class=), not a module (Module=)
End Type

'Reads the lines of a decoded project file into Modules (from 1) and returns how many there are. Lines are
'<key>=<value>; keys in any case. Module=<name>; <file> and Class=<name>; <file> lines make the program; Type
'must be Exe and Startup Sub Main; Console=Yes makes a console program (Project.IsConsole; Console=No, the same
'as none, a windowed one); Name is the program's name (Project.ProjectName), which Err.Source gives; CondComp the
'constants of conditional compilation its modules see (Project.ConditionalConstants, modConditional); forms and
'other parts are refused as not supported yet; other keys (ExeName32, versions, Reference, ...) do not change
'the program and are skipped, and so is everything from the first [section] on. Records an error in Project and
'returns 0 when the file cannot be used.
Public Function ReadProject(Project As SourceUnit, Modules() As ProjectModule) As Long
  Dim Position As Long
  Dim LineStart As Long
  Dim LineEnd As Long
  Dim Line As Long
  Dim Count As Long

  Position = 0
  Do While (Position < Project.TextLength)
    Line = (Line + 1)
    LineStart = Position
    Do While (Position < Project.TextLength)
      If ((Project.Text(Position) = 13) Or (Project.Text(Position) = 10)) Then Exit Do
      If IsInvisible(Project.Text(Position)) Then
        SetError Project, "The character " & CodePointName(Project.Text(Position)) & " is invisible or a special space; it is never allowed in a project file.", _
          Line, ((Position - LineStart) + 1)
        Exit Function
      End If
      Position = (Position + 1)
    Loop
    LineEnd = Position
    If (Position < Project.TextLength) Then
      If (Project.Text(Position) = 13) Then
        Position = (Position + 1)
        If (Position < Project.TextLength) Then
          If (Project.Text(Position) = 10) Then Position = (Position + 1)
        End If
      Else
        Position = (Position + 1)
      End If
    End If
    If Not ReadProjectLine(Project, Modules, Count, LineStart, LineEnd, Line) Then Exit Do
  Loop
  If HasError(Project) Then Exit Function
  If (Count = 0) Then
    SetError Project, "The project has no modules: it needs Module=<name>; <file> lines.", 0, 0
    Exit Function
  End If
  ReadProject = Count
End Function

'Reads one line of a project file (the code points LineStart to LineEnd - 1). Returns False when reading
'stops: at a [section] or after an error.
Private Function ReadProjectLine(Project As SourceUnit, Modules() As ProjectModule, Count As Long, ByVal LineStart As Long, _
                                 ByVal LineEnd As Long, ByVal Line As Long) As Boolean
  Dim First As Long
  Dim Equals As Long
  Dim Key As String
  Dim ValueStart As Long
  Dim ValueEnd As Long
  Dim Value As String
  Dim Problem As String
  Dim Given As String
  Dim Offset As Long

  First = SkipBlanks(Project, LineStart, LineEnd)
  If (First = LineEnd) Then
    ReadProjectLine = True
    Exit Function
  End If
  If (Project.Text(First) = 91) Then Exit Function   '[: the settings of add-ins and of VB6's compiler follow
  Equals = First
  Do While (Equals < LineEnd)
    If (Project.Text(Equals) = 61) Then Exit Do
    Equals = (Equals + 1)
  Loop
  If (Equals = LineEnd) Then
    SetError Project, "Each line of a project file is <key>=<value>; this one has no =.", Line, ((First - LineStart) + 1)
    Exit Function
  End If
  Key = FoldName(TrimmedText(Project, First, Equals))
  ValueStart = SkipBlanks(Project, (Equals + 1), LineEnd)
  ValueEnd = LineEnd
  Do While (ValueEnd > ValueStart)
    If Not IsBlank(Project.Text(ValueEnd - 1)) Then Exit Do
    ValueEnd = (ValueEnd - 1)
  Loop
  Value = CodePointsToText(Project.Text, ValueStart, (ValueEnd - ValueStart))
  Select Case Key
    Case "type"
      If (FoldName(Value) <> "exe") Then
        SetError Project, "Projects of type " & Value & " are not supported yet; only programs (Type=Exe).", Line, ((ValueStart - LineStart) + 1)
        Exit Function
      End If
    Case "startup"
      If (FoldName(Unquoted(Value)) <> "sub main") Then
        SetError Project, "A program that starts in " & Unquoted(Value) & " is not supported yet; it must start in Sub Main.", Line, ((ValueStart - LineStart) + 1)
        Exit Function
      End If
    Case "console"
      'Owner, 2026-12-13: "Console=Yes for console applications" (LANGUAGE.md, The console).
      Select Case FoldName(Value)
        Case "yes"
          Project.IsConsole = True
        Case "no"
          Project.IsConsole = False
        Case Else
          SetError Project, "Console takes Yes (a console program) or No (a windowed one), not " & Value & ".", Line, ((ValueStart - LineStart) + 1)
          Exit Function
      End Select
    Case "name"
      Project.ProjectName = Unquoted(Value)
    Case "condcomp"
      'The constants of conditional compilation, as VB6's .vbp has them: CondComp="A = 1 : B = 2" (modConditional).
      Problem = ReadGivenConstants(Unquoted(Value), Given, Offset)
      If (Len(Problem) > 0) Then
        If (Unquoted(Value) <> Value) Then Offset = (Offset + 1)
        SetError Project, "In CondComp, " & Problem, Line, ((ValueStart - LineStart) + Offset)
        Exit Function
      End If
      Project.ConditionalConstants = Given
    Case "module"
      If Not ReadModuleLine(Project, Modules, Count, ValueStart, ValueEnd, Line, LineStart, False) Then Exit Function
    Case "class"
      If Not ReadModuleLine(Project, Modules, Count, ValueStart, ValueEnd, Line, LineStart, True) Then Exit Function
    Case "form", "usercontrol", "propertypage", "userdocument", "designer", "object", "resfile32"
      SetError Project, TrimmedText(Project, First, Equals) & " lines are not supported yet: UBE compiles only modules (Module=) and classes (Class=) so far.", _
        Line, ((First - LineStart) + 1)
      Exit Function
  End Select
  ReadProjectLine = True
End Function

'Reads the value of a Module or Class line (IsClass), <name>; <file>, and adds the module. Returns False after
'an error.
Private Function ReadModuleLine(Project As SourceUnit, Modules() As ProjectModule, Count As Long, ByVal ValueStart As Long, _
                                ByVal ValueEnd As Long, ByVal Line As Long, ByVal LineStart As Long, ByVal IsClass As Boolean) As Boolean
  Dim Semicolon As Long
  Dim FileStart As Long
  Dim Name As String
  Dim File As String

  Semicolon = ValueStart
  Do While (Semicolon < ValueEnd)
    If (Project.Text(Semicolon) = 59) Then Exit Do
    Semicolon = (Semicolon + 1)
  Loop
  If (Semicolon < ValueEnd) Then
    Name = TrimmedText(Project, ValueStart, Semicolon)
    FileStart = SkipBlanks(Project, (Semicolon + 1), ValueEnd)
    File = CodePointsToText(Project.Text, FileStart, (ValueEnd - FileStart))
  End If
  If ((Len(Name) = 0) Or (Len(File) = 0)) Then
    If IsClass Then
      SetError Project, "A class line is Class=<name>; <file>, the class's name and its file.", Line, ((ValueStart - LineStart) + 1)
    Else
      SetError Project, "A module line is Module=<name>; <file>, the module's name and its file.", Line, ((ValueStart - LineStart) + 1)
    End If
    Exit Function
  End If
  If (Count = 0) Then
    ReDim Modules(1 To 8) As ProjectModule
  ElseIf (Count = UBound(Modules)) Then
    ReDim Preserve Modules(1 To (Count * 2&)) As ProjectModule
  End If
  Count = (Count + 1)
  Modules(Count).Name = Name
  Modules(Count).Path = JoinedPath(Project.Path, File)
  Modules(Count).Line = Line
  Modules(Count).Column = ((FileStart - LineStart) + 1)
  Modules(Count).IsClass = IsClass
  ReadModuleLine = True
End Function

'Returns the first position from Start on that is no space or tab (End when there is none).
Private Function SkipBlanks(Project As SourceUnit, ByVal Start As Long, ByVal Finish As Long) As Long
  Do While (Start < Finish)
    If Not IsBlank(Project.Text(Start)) Then Exit Do
    Start = (Start + 1)
  Loop
  SkipBlanks = Start
End Function

'Tells whether a code point is a space or a tab.
Private Function IsBlank(ByVal Code As Long) As Boolean
  IsBlank = ((Code = 32) Or (Code = 9))
End Function

'Returns the text of the code points Start to Finish - 1 without spaces and tabs at either end.
Private Function TrimmedText(Project As SourceUnit, ByVal Start As Long, ByVal Finish As Long) As String
  Start = SkipBlanks(Project, Start, Finish)
  Do While (Finish > Start)
    If Not IsBlank(Project.Text(Finish - 1)) Then Exit Do
    Finish = (Finish - 1)
  Loop
  TrimmedText = CodePointsToText(Project.Text, Start, (Finish - Start))
End Function

'Returns a value without the quotes around it, as VB6 writes Startup="Sub Main".
Private Function Unquoted(ByVal Value As String) As String
  If (Len(Value) >= 2) Then
    If ((Left$(Value, 1) = """") And (Right$(Value, 1) = """")) Then
      Unquoted = Mid$(Value, 2, (Len(Value) - 2))
      Exit Function
    End If
  End If
  Unquoted = Value
End Function

'Returns the path of a file the project names: as it is when it is absolute, otherwise in the project's
'folder (it may go up with ..\). The host reads it as its system does (HostProjectPath: \ is / on Linux).
Private Function JoinedPath(ByVal ProjectPath As String, ByVal File As String) As String
  Dim Index As Long
  Dim Folder As String

  File = HostProjectPath(File)
  If ((Left$(File, 1) = "\") Or (Left$(File, 1) = "/") Or (Mid$(File, 2, 1) = ":")) Then
    JoinedPath = File
    Exit Function
  End If
  For Index = Len(ProjectPath) To 1 Step -1
    If ((Mid$(ProjectPath, Index, 1) = "\") Or (Mid$(ProjectPath, Index, 1) = "/")) Then
      Folder = Left$(ProjectPath, Index)
      Exit For
    End If
  Next Index
  JoinedPath = Folder & File
End Function

'Tells whether a path names a project file (.UBE, or VB6's .vbp) rather than a single source file.
Public Function IsProjectPath(ByVal Path As String) As Boolean
  Dim Extension As String

  If (Len(Path) < 4) Then Exit Function
  Extension = FoldName(Right$(Path, 4))
  IsProjectPath = ((Extension = ".ube") Or (Extension = ".vbp"))
End Function
