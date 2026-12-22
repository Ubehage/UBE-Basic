Attribute VB_Name = "modBuild"
'Makes a program from its IR for the system it is made for, its target (Windows or Linux), whatever system the
'compiler runs on (the host): the target's start-up code goes with the IR (modTargetWindows, modTargetLinux),
'then LLVM's tools, found where the host keeps them (HostLlvmFolder), turn it into the program in a temporary
'folder, and it is moved into place.
Option Explicit

Public Const TARGET_WINDOWS As Long = 1
Public Const TARGET_LINUX As Long = 2

'Returns the target a name on the command line means ("windows" or "linux", in any case), or 0 for another.
Public Function TargetOfName(ByVal Name As String) As Long
  If (FoldName(Name) = FoldName("windows")) Then
    TargetOfName = TARGET_WINDOWS
  ElseIf (FoldName(Name) = FoldName("linux")) Then
    TargetOfName = TARGET_LINUX
  End If
End Function

'Returns the folder of the library's part for a target, in std-lib (win-lib or lin-lib).
Public Function TargetLibraryFolder(ByVal Target As Long) As String
  If (Target = TARGET_LINUX) Then TargetLibraryFolder = "lin-lib" Else TargetLibraryFolder = "win-lib"
End Function

'Returns the project file of the library's part for a target (UBEWin.vbp or UBELin.vbp).
Public Function TargetLibraryProject(ByVal Target As Long) As String
  If (Target = TARGET_LINUX) Then TargetLibraryProject = "UBELin.vbp" Else TargetLibraryProject = "UBEWin.vbp"
End Function

'Returns the IR of a target's start-up code and the routines the program's IR calls (WindowsStartupIR,
'LinuxStartupIR); ContextSize: the bytes of a thread's context (modCheck LayoutPerThread).
Public Function StartupIR(ByVal Target As Long, ByVal MainIsFunction As Boolean, ByVal UsesMemory As Boolean, ByVal ContextSize As Long) As String
  If (Target = TARGET_LINUX) Then
    StartupIR = LinuxStartupIR(MainIsFunction, UsesMemory, ContextSize)
  Else
    StartupIR = WindowsStartupIR(MainIsFunction, UsesMemory, ContextSize)
  End If
End Function

'Returns the start of a target's @ube.thread.context (T43): when the caller's frame is on the main thread's stack
'(below its context, at the top of that stack, and above its stack limit less Spare), it returns the main thread's
'context; else it goes on at the block %other.
Public Function MainStackTest(ByVal Spare As Long) As String
  MainStackTest = "  %main = load ptr, ptr @ube.main.ctx" & vbLf & _
    "  %sp = call ptr @llvm.frameaddress.p0(i32 0)" & vbLf & _
    "  %at = ptrtoint ptr %sp to i64" & vbLf & _
    "  %top = ptrtoint ptr %main to i64" & vbLf & _
    "  %mainlimitp = getelementptr i8, ptr %main, i64 " & CStr(CONTEXT_STACK_LIMIT) & vbLf & _
    "  %mainlimit = load i64, ptr %mainlimitp" & vbLf & _
    "  %bottom = sub i64 %mainlimit, " & CStr(Spare) & vbLf & _
    "  %under = icmp ult i64 %at, %top" & vbLf & _
    "  %over = icmp uge i64 %at, %bottom" & vbLf & _
    "  %onmain = and i1 %under, %over" & vbLf & _
    "  br i1 %onmain, label %ismain, label %other" & vbLf & _
    "ismain:" & vbLf & "  ret ptr %main" & vbLf
End Function

'Returns the IR that stores the stack limit of a new thread's context (Context, T43): its lowest stack address
'(Low) plus a quarter of its stack (up to High), at most Most, kept free for the system's own calls.
Public Function ThreadLimit(ByVal Low As String, ByVal High As String, ByVal Context As String, ByVal Most As Long) As String
  ThreadLimit = "  %stacksize = sub i64 " & High & ", " & Low & vbLf & _
    "  %quarter = lshr i64 %stacksize, 2" & vbLf & _
    "  %large = icmp ugt i64 %quarter, " & CStr(Most) & vbLf & _
    "  %spare = select i1 %large, i64 " & CStr(Most) & ", i64 %quarter" & vbLf & _
    "  %limit = add i64 " & Low & ", %spare" & vbLf & _
    "  %limitp = getelementptr i8, ptr " & Context & ", i64 " & CStr(CONTEXT_STACK_LIMIT) & vbLf & _
    "  store i64 %limit, ptr %limitp" & vbLf
End Function

'Makes the program OutputPath for a target from its IR, the texts in IRParts one after the other (never joined
'into one String: HostWriteTextParts); IsConsole tells a Windows program to be a console program. Returns 0, or
'EXIT_CANNOT_RUN or EXIT_INTERNAL_ERROR with the reason in Problem. Its temporary files are always removed.
Public Function MakeProgram(ByVal Target As Long, IRParts() As String, ByVal OutputPath As String, ByVal IsConsole As Boolean, ByRef Problem As String) As Long
  Dim ToolFolder As String
  Dim TempFolder As String

  ToolFolder = HostLlvmFolder()
  If (Len(ToolFolder) = 0) Then
    'Only the Linux host gives no folder: none in PATH holds LLVM's tools.
    Problem = "LLVM was not found in " & HostLlvmSearched() & ". UBE needs LLVM (clang and ld.lld) to make programs."
    MakeProgram = EXIT_CANNOT_RUN
    Exit Function
  End If
  If (Target = TARGET_LINUX) Then
    If Not (HasTool(ToolFolder, "clang") And HasTool(ToolFolder, "ld.lld")) Then
      Problem = "LLVM was not found in """ & ToolFolder & """. UBE needs LLVM (clang and ld.lld) to make programs for Linux."
      MakeProgram = EXIT_CANNOT_RUN
      Exit Function
    End If
  ElseIf Not (HasTool(ToolFolder, "clang") And HasTool(ToolFolder, "lld-link") And HasTool(ToolFolder, "llvm-dlltool")) Then
    Problem = "LLVM was not found in """ & ToolFolder & """. UBE needs LLVM (clang, lld-link and llvm-dlltool) to make programs."
    MakeProgram = EXIT_CANNOT_RUN
    Exit Function
  End If
  TempFolder = HostNewTempFolder()
  If (Len(TempFolder) = 0) Then
    Problem = "No folder for temporary files could be made."
    MakeProgram = EXIT_CANNOT_RUN
    Exit Function
  End If
  If (Target = TARGET_LINUX) Then
    MakeProgram = LinuxBuild(IRParts, OutputPath, ToolFolder, TempFolder, Problem)
  Else
    MakeProgram = WindowsBuild(IRParts, OutputPath, IsConsole, ToolFolder, TempFolder, Problem)
  End If
  RemoveBuildFiles TempFolder
End Function

'Writes a file a build needs into TempFolder: the program's IR (IRParts, then the long String constants: modEmit,
'WriteStreamedStrings) as program.ll, else another file's Text. Returns 0, or EXIT_CANNOT_RUN (EXIT_INTERNAL_ERROR for a
'fault in UBE) with the reason in Problem.
Public Function WriteBuildFile(ByVal TempFolder As String, ByVal FileName As String, ByVal Text As String, IRParts() As String, ByRef Problem As String) As Long
  Dim ErrorCode As Long
  Dim Title As String
  Dim FilePath As String

  FilePath = TempFolder & FileName
  If (FileName = "program.ll") Then
    Title = "the program's IR"
    ErrorCode = HostWriteTextParts(FilePath, IRParts)
    If (ErrorCode = 0) Then ErrorCode = WriteStreamedStrings(TempFolder & FileName, Title, FilePath)
    If (ErrorCode < 0) Then
      'A run-time error, minus its number (without memory: 7, or 14 in VB6): the IR's pieces or a long String constant
      'did not fit in memory (T45 item 9), or a fault in UBE.
      If ((ErrorCode = -7) Or (ErrorCode = -14)) Then
        Problem = "There is not memory enough to write " & Title & " into the program: the compiler ran out of memory."
        WriteBuildFile = EXIT_CANNOT_RUN
      Else
        Problem = "run-time error " & CStr(-ErrorCode) & " while writing " & Title & " into " & FileName & "."
        WriteBuildFile = EXIT_INTERNAL_ERROR
      End If
      Exit Function
    End If
  Else
    ErrorCode = HostWriteTextFile(FilePath, Text)
  End If
  If (ErrorCode <> 0) Then
    'The file that failed, by its whole path (strings.bin when WriteStreamedStrings failed there), and for one another
    'program held, how long the compile waited for it (HostFileErrorText).
    Problem = "The temporary file """ & FilePath & """ cannot be written: " & HostFileErrorText(ErrorCode)
    WriteBuildFile = EXIT_CANNOT_RUN
  End If
End Function

'Removes the files any target's build may leave in TempFolder (each only when it is there), then the folder.
Private Sub RemoveBuildFiles(ByVal TempFolder As String)
  HostDeleteFile TempFolder & "program.ll"
  HostDeleteFile TempFolder & "strings.bin"
  HostDeleteFile TempFolder & "program.obj"
  HostDeleteFile TempFolder & "program.exe"
  HostDeleteFile TempFolder & "kernel32.def"
  HostDeleteFile TempFolder & "kernel32.lib"
  HostDeleteFile TempFolder & "program.o"
  HostDeleteFile TempFolder & "program"
  HostDeleteFile TempFolder & "libc.s"
  HostDeleteFile TempFolder & "libc.o"
  HostDeleteFile TempFolder & "libc.so.6"
  HostRemoveFolder TempFolder
End Sub

'Moves the program a linker made in TempFolder (Made) to OutputPath, once it is there: a link that fails halfway
'leaves an older program of that name untouched, and a linker that reports success without making the program
'is not taken at its word (T34 a9). Returns 0, or EXIT_CANNOT_RUN with the reason in Problem.
Public Function PlaceProgram(ByVal ToolFolder As String, ByVal Linker As String, ByVal TempFolder As String, ByVal Made As String, ByVal OutputPath As String, ByRef Problem As String) As Long
  Dim ErrorCode As Long

  If (HostPathKind(TempFolder & Made) <> PATH_FILE) Then
    Problem = """" & HostToolPath(ToolFolder, Linker) & """ reported success, but the program it was to make is not there; check that LLVM works and " & _
      "that nothing removes new programs from """ & TempFolder & """."
    PlaceProgram = EXIT_CANNOT_RUN
    Exit Function
  End If
  ErrorCode = HostMoveFile(TempFolder & Made, OutputPath)
  If (ErrorCode <> 0) Then
    Problem = "The output program """ & OutputPath & """ cannot be written: " & HostFileErrorText(ErrorCode)
    PlaceProgram = EXIT_CANNOT_RUN
  End If
End Function

'Runs one LLVM tool (its name without the host's ending, such as "clang") from ToolFolder in the folder WorkFolder
'(the build's temporary folder): Arguments name its files there by their names alone, as LLVM's tools make each file
'they write under a name made from its path with every % replaced by a random digit (a temporary folder with a % in its
'path, such as TEMP=C:\T\a%b, made every compile fail with "no such file or directory" until 0.0.296). Returns 0, or
'EXIT_INTERNAL_ERROR with what went wrong in Problem; EXIT_CANNOT_RUN when the tool ran out of memory (LLVM's "LLVM
'ERROR: out of memory", measured 2026-12-22 with clang 23 in a Job Object of 450 MB): the PC's memory, not a fault; the
'same when the compiler has no memory left to start it (HostRunProgram gives minus a run-time error's number) or the
'system has none to start it (HostIsMemoryError: CreateProcessW's 8, 14 or 1455; posix_spawn's ENOMEM), and when the
'system lets no more processes be started (HostIsProcessLimitError: posix_spawn's EAGAIN, CreateProcessW's 1816 in a job
'that limits its processes).
Public Function RunTool(ByVal ToolFolder As String, ByVal Tool As String, ByVal Arguments As String, ByVal WorkFolder As String, ByRef Problem As String) As Long
  Dim ErrorCode As Long
  Dim ExitCode As Long
  Dim Output As String
  Dim ToolPath As String

  ToolPath = HostToolPath(ToolFolder, Tool)
  ErrorCode = HostRunProgram(ToolPath, Arguments, WorkFolder, ExitCode, Output)
  If ((ErrorCode = -7) Or (ErrorCode = -14)) Then
    'A run-time error in the host (the Linux host gives minus its number): no memory to start the tool or read its output.
    Problem = "There is not memory enough to run """ & ToolPath & """: the compiler ran out of memory."
    RunTool = EXIT_CANNOT_RUN
  ElseIf (ErrorCode < 0) Then
    Problem = "run-time error " & CStr(-ErrorCode) & " while running """ & ToolPath & """."
    RunTool = EXIT_INTERNAL_ERROR
  ElseIf HostIsMemoryError(ErrorCode) Then
    'The system had no memory left to start the tool (fourth fix round of 0.0.296; it was an internal error).
    Problem = "There is not memory enough to start """ & ToolPath & """: " & HostErrorText(ErrorCode)
    RunTool = EXIT_CANNOT_RUN
  ElseIf HostIsProcessLimitError(ErrorCode) Then
    'The system lets no more processes be started (Linux' EAGAIN; fifth fix round of 0.0.296: it was called a memory
    'error, although memory was free; Windows' 1816 since the sixth fix round: it was an internal error).
    Problem = """" & ToolPath & """ could not be started: the system lets no more processes be started now (a limit on the number of processes or threads, such as the user's, was reached). Close some programs and compile again."
    RunTool = EXIT_CANNOT_RUN
  ElseIf (ErrorCode <> 0) Then
    Problem = """" & ToolPath & """ could not be started: " & HostErrorText(ErrorCode)
    RunTool = EXIT_INTERNAL_ERROR
  ElseIf (ExitCode <> 0) Then
    If (InStr(Output, "LLVM ERROR: out of memory") > 0) Then
      Problem = "There is not memory enough for """ & ToolPath & """ to make the program: it ran out of memory."
      RunTool = EXIT_CANNOT_RUN
    Else
      Problem = """" & ToolPath & """ failed with exit code " & CStr(ExitCode) & ": " & Output
      RunTool = EXIT_INTERNAL_ERROR
    End If
  End If
End Function

'Returns one line of module assembly: a label or a directive.
Public Function AsmLine(ByVal Text As String) As String
  AsmLine = "module asm """ & Text & """" & vbLf
End Function

'Returns one instruction of module assembly, indented.
Public Function AsmCode(ByVal Instruction As String) As String
  AsmCode = "module asm ""\09" & Instruction & """" & vbLf
End Function

'Tells whether a tool (its name without the host's ending) is in a folder.
Private Function HasTool(ByVal Folder As String, ByVal Tool As String) As Boolean
  HasTool = (HostPathKind(HostToolPath(Folder, Tool)) = PATH_FILE)
End Function
