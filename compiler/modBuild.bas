Attribute VB_Name = "modBuild"
'Makes a program from its IR for the system it is made for, its target (Windows or Linux), whatever system the
'compiler runs on (the host): the target's start-up code goes with the IR (modTargetWindows, modTargetLinux),
'then LLVM's tools, found where the host keeps them (HostLlvmFolder), turn it into the program in a temporary
'folder, and it is moved into place.
Option Explicit

Public Const TARGET_WINDOWS As Long = 1
Public Const TARGET_LINUX As Long = 2
'How much of a tool's output a message keeps (ToolOutputExcerpt): its first and its last characters, the place of an
'error and the end of a backtrace. Until fix round 4 of 0.0.298 the whole output went into the message, up to 8 MB, and
'a message that large could not be made when memory was short.
Private Const TOOL_OUTPUT_HEAD As Long = 4096
Private Const TOOL_OUTPUT_TAIL As Long = 2048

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

'A target's list of the functions of its system library that its start-up code calls (modTargetWindows KERNEL32_FLOOR,
'modTargetLinux LIBC_FLOOR and the others): each between bars, as its IR declaration without "declare", the linkage and
'nounwind ("|void @ExitProcess(i32) noreturn|ptr @GetProcessHeap()|"). The declarations, the names given to the linker
'and the names a Declare is bound to (modEmit BoundImport) all come from such a list, so they never differ.

'Returns the IR declaration of each function of a list (Imports), with Linkage ("dllimport " or "") and nounwind.
Public Function ImportDeclarations(ByVal Imports As String, ByVal Linkage As String) As String
  Dim Start As Long
  Dim Finish As Long
  Dim Text As String

  Start = 2
  Do While (Start < Len(Imports))
    Finish = InStr(Start, Imports, "|")
    If (Finish = 0) Then Exit Do
    Text = Text & "declare " & Linkage & Mid$(Imports, Start, (Finish - Start)) & " nounwind" & vbLf
    Start = (Finish + 1)
  Loop
  ImportDeclarations = Text
End Function

'Returns the name of each function of a list (Imports), each followed by a line end (vbLf).
Public Function ImportNames(ByVal Imports As String) As String
  Dim Start As Long
  Dim Finish As Long
  Dim Text As String

  Start = InStr(Imports, " @")
  Do While (Start > 0)
    Finish = InStr(Start, Imports, "(")
    If (Finish = 0) Then Exit Do
    Text = Text & Mid$(Imports, (Start + 2), ((Finish - Start) - 2)) & vbLf
    Start = InStr(Finish, Imports, " @")
  Loop
  ImportNames = Text
End Function

'Tells whether a list (Imports) has the function Name, with the case as written.
Public Function ImportListed(ByVal Imports As String, ByVal Name As String) As Boolean
  If (Len(Name) = 0) Then Exit Function
  ImportListed = (InStr(Imports, " @" & Name & "(") > 0)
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
        Problem = CaughtErrorText(-ErrorCode, "", "write " & Title & " into the program")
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
'that limits its processes), and when the system ended the tool for lack of memory (HostToolOutOfMemory: Windows'
'0xC000012D; fix round 7 of 0.0.298). EXIT_CANNOT_RUN too, with "could not be started" and the system's words, when the
'system cannot start the tool: a start error in the host's list (HostIsStartError: ENOENT, EACCES, ENOEXEC; Windows' 2,
'3, 5, 193, 216), Linux' loader ending it with 127 and its own words, or Windows ending it with a loader status (a DLL it
'needs not found, 0xC0000135, or failing to start, 0xC0000142; HostToolNotLoaded): the tool or the machine stands in the
'way, not a fault in UBE, and no lack of memory is claimed (fix round 6 of 0.0.298: these were EXIT_INTERNAL_ERROR, a
'start error since 0.0.296 and a loader status always). EXIT_CANNOT_RUN also when the tool's work folder (the
'build's temporary folder) is gone, which the system gives as a start error (0.0.300).
'EXIT_INTERNAL_ERROR otherwise: any other start error (one UBE causes, such as Linux' EINVAL for a ChrW$(0) in a path or
'ENOSYS when environ is not found), or a tool that ran and failed.
Public Function RunTool(ByVal ToolFolder As String, ByVal Tool As String, ByVal Arguments As String, ByVal WorkFolder As String, ByRef Problem As String) As Long
  Dim ErrorCode As Long
  Dim ExitCode As Long
  Dim Output As String
  Dim ToolPath As String
  Dim Words As String
  Dim Reason As String

  ToolPath = HostToolPath(ToolFolder, Tool)
  ErrorCode = HostRunProgram(ToolPath, Arguments, WorkFolder, ExitCode, Output)
  If ((ErrorCode = -7) Or (ErrorCode = -14)) Then
    'A run-time error in the host, which gives minus its number (every host, since 0.0.298): no memory to start the tool
    'or read its output.
    Problem = CaughtErrorText(-ErrorCode, "", "run """ & ToolPath & """")
    RunTool = EXIT_CANNOT_RUN
  ElseIf (ErrorCode < 0) Then
    Problem = "run-time error " & CStr(-ErrorCode) & " while running """ & ToolPath & """."
    RunTool = EXIT_INTERNAL_ERROR
  ElseIf ((ErrorCode <> 0) And (HostPathKind(WorkFolder) <> PATH_FOLDER)) Then
    'The tool's work folder, the build's temporary folder, is gone (another program removed it while the compile ran):
    'the system cannot start a program in it (Linux' posix_spawn gives ENOENT, Windows' CreateProcessW 267). Exit code 2,
    'and the folder is named: until 0.0.300 Linux said "could not be started: No such file or directory", as for a tool
    'that is not there, and Windows gave an internal error.
    Problem = """" & ToolPath & """ could not be started: its work folder """ & WorkFolder & """, the compile's temporary folder, is gone; another program removed it while the compile ran. Compile again."
    RunTool = EXIT_CANNOT_RUN
  ElseIf HostIsMemoryError(ErrorCode) Then
    'The system had no memory left to start the tool (fourth fix round of 0.0.296; it was an internal error).
    Problem = "There is not memory enough to start """ & ToolPath & """: " & HostErrorText(ErrorCode)
    RunTool = EXIT_CANNOT_RUN
  ElseIf HostIsProcessLimitError(ErrorCode) Then
    'The system lets no more processes be started (Linux' EAGAIN; fifth fix round of 0.0.296: it was called a memory
    'error, although memory was free; Windows' 1816 since the sixth fix round: it was an internal error).
    Problem = """" & ToolPath & """ could not be started: the system lets no more processes be started now (a limit on the number of processes or threads, such as the user's, was reached). Close some programs and compile again."
    RunTool = EXIT_CANNOT_RUN
  ElseIf HostIsStartError(ErrorCode) Then
    'The system could not start the tool (a file that is not there, one it may not run, one that is no program): the
    'tool or the machine, exit code 2 (fix round 6 of 0.0.298: it was 3). Only the host's list of such errors: any other
    'start error, such as one UBE causes (Linux' EINVAL for a ChrW$(0) in a path the compiler made), stays an internal
    'error, below (fix round 7). Windows' texts for 193 and 216 hold the insert "%1": the tool's file name, so that its
    'path is in the message once (fix round 7: the whole path was there twice).
    Problem = ""
    Words = Replace(HostErrorText(ErrorCode), "%1", Mid$(ToolPath, (Len(ToolFolder) + 1)))
    If (Len(Words) > 0) Then Problem = """" & ToolPath & """ could not be started: " & Words
    'A statement here that gets no memory raises 7, which goes up from RunTool (no handler; the memory message and
    'exit code 2). HostErrorText never gives "", so the check below is from the rule before 0.0.300.
    If (Len(Problem) = 0) Then HostNoteOutOfMemory
    RunTool = EXIT_CANNOT_RUN
  ElseIf (ErrorCode <> 0) Then
    'Any other error of the start: a fault in UBE (fix round 7 of 0.0.298; fix round 6 had made every start error exit
    'code 2). No memory for the message raises 7, which goes up from RunTool (no handler; the memory message and exit
    'code 2); the check of "" below is from the rule before 0.0.300.
    Problem = ""
    Problem = """" & ToolPath & """ could not be started: " & HostErrorText(ErrorCode)
    RunTool = EXIT_INTERNAL_ERROR
    If (Len(Problem) = 0) Then
      HostNoteOutOfMemory
      RunTool = EXIT_CANNOT_RUN
    End If
  ElseIf (ExitCode <> 0) Then
    If (InStr(Output, "LLVM ERROR: out of memory") > 0) Then
      Problem = "There is not memory enough for """ & ToolPath & """ to make the program: it ran out of memory."
      RunTool = EXIT_CANNOT_RUN
    ElseIf HostToolOutOfMemory(ExitCode) Then
      'The system ended the tool because it got no more memory (Windows' STATUS_COMMITMENT_LIMIT, 0xC000012D: clang,
      'lld-link and llvm-dlltool in a job of 3 or 4 MB, measured 2026-12-23): exit code 2 and the memory message (fix
      'round 7 of 0.0.298: it was "failed with exit code -1073741523", an internal error).
      Problem = "There is not memory enough for """ & ToolPath & """ to make the program: it ran out of memory."
      RunTool = EXIT_CANNOT_RUN
    Else
      'What the tool wrote, cut to its first and last characters (ToolOutputExcerpt). Without memory for it, error 7
      'goes up from RunTool (no handler); the check of "" below is from the rule before 0.0.300.
      Words = ToolOutputExcerpt(Output)
      If ((Len(Words) = 0) And (Len(Output) > 0)) Then
        Problem = ""
        HostNoteOutOfMemory
        RunTool = EXIT_CANNOT_RUN
        Exit Function
      End If
      Problem = ""
      If HostToolNotLoaded(ExitCode, Words) Then
        'The system could not load the tool (Linux' loader: a library missing, damaged, or not mappable under a
        'limit; Windows: a DLL it needs not found or failing to start): the loader's own words on Linux, the status in
        'plain words on Windows (HostToolNotLoadedText), and exit code 2, as for LLVM not found: the tool or the
        'machine, not a fault in UBE (fix round 5 of 0.0.298 on Linux, fix round 6 on Windows; 0.0.297 said "failed
        'with exit code 127", an internal error, and Windows "failed with exit code -1073741515"). Why the loader
        'failed is not guessed; a text that got no memory leaves the message "" (the fixed line, below).
        Reason = HostToolNotLoadedText(ExitCode, Words)
        If (Len(Reason) > 0) Then Problem = """" & ToolPath & """ could not be started: " & Reason
        RunTool = EXIT_CANNOT_RUN
      ElseIf (Len(Words) = 0) Then
        'It wrote nothing (a tool that crashed: Windows' 0xC0000005 is -1073741819): no ": " with nothing after it.
        Problem = """" & ToolPath & """ failed with exit code " & CStr(ExitCode) & " and wrote nothing."
        RunTool = EXIT_INTERNAL_ERROR
      Else
        Problem = """" & ToolPath & """ failed with exit code " & CStr(ExitCode) & ": " & Words
        RunTool = EXIT_INTERNAL_ERROR
      End If
      'A message left "" (HostToolNotLoadedText gives "" when its text gets no memory; any other statement here that
      'gets no memory raises 7, which goes up): the caller writes the host's fixed line, which always
      'comes with exit code 2 (until fix round 5 of 0.0.298 it came with 3 here).
      If (Len(Problem) = 0) Then
        HostNoteOutOfMemory
        RunTool = EXIT_CANNOT_RUN
      End If
    End If
  End If
End Function

'Returns a tool's output for a message: all of it when it is short, else its first TOOL_OUTPUT_HEAD and last
'TOOL_OUTPUT_TAIL characters with how many were left out between them. A cut that would split a surrogate pair (a
'character beyond U+FFFF) moves by one unit, so that the pair is left out whole (fix round 5 of 0.0.298: half a pair
'could end the head or start the tail). Output is ByRef: no copy of it is made.
Private Function ToolOutputExcerpt(Output As String) As String
  Dim Head As Long
  Dim Tail As Long

  If (Len(Output) <= (TOOL_OUTPUT_HEAD + TOOL_OUTPUT_TAIL)) Then
    ToolOutputExcerpt = Output
  Else
    Head = TOOL_OUTPUT_HEAD
    If IsSurrogateUnit(Output, Head, &HD800&) Then Head = (Head - 1)
    Tail = TOOL_OUTPUT_TAIL
    If IsSurrogateUnit(Output, ((Len(Output) - Tail) + 1), &HDC00&) Then Tail = (Tail - 1)
    ToolOutputExcerpt = Left$(Output, Head) & " ... (" & CStr((Len(Output) - Head) - Tail) & _
      " characters left out) ... " & Right$(Output, Tail)
  End If
End Function

'Tells whether the UTF-16 unit at Position (from 1) of Text is half of a surrogate pair: a high one (First &HD800) or a
'low one (First &HDC00).
Private Function IsSurrogateUnit(Text As String, ByVal Position As Long, ByVal First As Long) As Boolean
  Dim Unit As Long

  Unit = (AscW(Mid$(Text, Position, 1)) And &HFFFF&)
  IsSurrogateUnit = ((Unit >= First) And (Unit <= (First + &H3FF&)))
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
