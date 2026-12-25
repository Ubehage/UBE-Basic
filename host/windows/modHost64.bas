Attribute VB_Name = "modHost"
'The Windows host of the 64-bit compiler, which UBE builds from bootstrap\UBE64.ube: the only module that
'talks to the operating system (command line, console, files, exit). It has the same public procedures as
'modHost.bas, the seed's 32-bit host for VB6; here pointers and handles are LongPtr and records go to Windows
'by their address (VarPtr), sized by LenB as laid out on 64-bit Windows.
Option Explicit

Public Const PATH_MISSING As Long = 0
Public Const PATH_FILE As Long = 1
Public Const PATH_FOLDER As Long = 2

Private Const STD_OUTPUT_HANDLE As Long = -11
Private Const STD_ERROR_HANDLE As Long = -12
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10&
Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = &H1&
Private Const FILE_SHARE_WRITE As Long = &H2&
Private Const OPEN_EXISTING As Long = 3
Private Const OPEN_ALWAYS As Long = 4
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80&
Private Const ERROR_ALREADY_EXISTS As Long = 183
Private Const NO_ERROR As Long = 0
Private Const FORMAT_MESSAGE_FROM_SYSTEM As Long = &H1000&
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200&

Private Type SECURITY_ATTRIBUTES
  nLength As Long
  lpSecurityDescriptor As LongPtr
  bInheritHandle As Long
End Type

Private Type STARTUPINFO
  cb As Long
  lpReserved As LongPtr
  lpDesktop As LongPtr
  lpTitle As LongPtr
  dwX As Long
  dwY As Long
  dwXSize As Long
  dwYSize As Long
  dwXCountChars As Long
  dwYCountChars As Long
  dwFillAttribute As Long
  dwFlags As Long
  wShowWindow As Integer
  cbReserved2 As Integer
  lpReserved2 As LongPtr
  hStdInput As LongPtr
  hStdOutput As LongPtr
  hStdError As LongPtr
End Type

Private Type PROCESS_INFORMATION
  hProcess As LongPtr
  hThread As LongPtr
  dwProcessId As Long
  dwThreadId As Long
End Type

Private Declare Function GetCommandLineW Lib "kernel32" () As LongPtr
Private Declare Function SetErrorMode Lib "kernel32" (ByVal uMode As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, ByRef lpMode As Long) As Long
Private Declare Function WriteConsoleW Lib "kernel32" (ByVal hConsoleOutput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfCharsToWrite As Long, ByRef lpNumberOfCharsWritten As Long, ByVal lpReserved As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function GetFileSize Lib "kernel32" (ByVal hFile As LongPtr, ByRef lpFileSizeHigh As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, ByVal dwFlags As Long) As Long
Private Declare Function FormatMessageW Lib "kernel32" (ByVal dwFlags As Long, ByVal lpSource As LongPtr, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As LongPtr, ByVal nSize As Long, ByVal Arguments As LongPtr) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function GetTempPathW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr) As Long
Private Declare Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare Function RemoveDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr) As Long
Private Declare Function GetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function CreatePipe Lib "kernel32" (ByRef phReadPipe As LongPtr, ByRef phWritePipe As LongPtr, ByVal lpPipeAttributes As LongPtr, ByVal nSize As Long) As Long
Private Declare Function SetHandleInformation Lib "kernel32" (ByVal hObject As LongPtr, ByVal dwMask As Long, ByVal dwFlags As Long) As Long
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, ByVal lpStartupInfo As LongPtr, ByVal lpProcessInformation As LongPtr) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByRef lpExitCode As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal uExitCode As Long) As Long
Private Declare Function GetModuleFileNameW Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
Private Declare Function FindFirstFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal lpFindFileData As LongPtr) As LongPtr
Private Declare Function FindNextFileW Lib "kernel32" (ByVal hFindFile As LongPtr, ByVal lpFindFileData As LongPtr) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function RtlGetLastNtStatus Lib "ntdll" () As Long
Private Declare Function CreateToolhelp32Snapshot Lib "kernel32" (ByVal dwFlags As Long, ByVal th32ProcessID As Long) As LongPtr
Private Declare Function Process32FirstW Lib "kernel32" (ByVal hSnapshot As LongPtr, ByVal lppe As LongPtr) As Long
Private Declare Function Process32NextW Lib "kernel32" (ByVal hSnapshot As LongPtr, ByVal lppe As LongPtr) As Long
Private Declare Function QueryFullProcessImageNameW Lib "kernel32" (ByVal hProcess As LongPtr, ByVal dwFlags As Long, ByVal lpExeName As LongPtr, ByRef lpdwSize As Long) As Long
Private Declare Function GetFileInformationByHandle Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpFileInformation As LongPtr) As Long

'The library's project file (the list of its portable modules), from a folder the compiler looks in.
Private Const LIBRARY_PROJECT As String = "std-lib\UBECore.vbp"
'The longest path Windows gives back here (with the \\?\ form).
Private Const PATH_BUFFER As Long = 32768

Private Const CREATE_ALWAYS As Long = 2
Private Const MOVEFILE_REPLACE_EXISTING As Long = 1
Private Const MOVEFILE_COPY_ALLOWED As Long = 2
Private Const CP_ACP As Long = 0
Private Const CP_UTF8 As Long = 65001
Private Const HANDLE_FLAG_INHERIT As Long = 1
Private Const STARTF_USESTDHANDLES As Long = &H100&
Private Const CREATE_NO_WINDOW As Long = &H8000000
Private Const INFINITE As Long = -1
Private Const ERROR_FILE_TOO_LARGE As Long = 223
Private Const FILE_APPEND_DATA As Long = 4
Private Const READ_CHUNK As Long = 65536
Private Const SYNCHRONIZE As Long = &H100000
Private Const WAIT_OBJECT_0 As Long = 0
Private Const ERROR_INVALID_PARAMETER As Long = 87
'Exit statuses Windows' loader ends a program with (HostToolNotLoaded): a DLL it needs not found, or failing to start.
Private Const STATUS_DLL_NOT_FOUND As Long = &HC0000135
Private Const STATUS_DLL_INIT_FAILED As Long = &HC0000142
'The status Windows ends a program with when its memory cannot be committed (HostToolOutOfMemory).
Private Const STATUS_COMMITMENT_LIMIT As Long = &HC000012D
'The system shows no box when a program cannot load a DLL or a drive has no disk, and gives the error instead (HostStart).
Private Const SEM_FAILCRITICALERRORS As Long = 1
Private Const SEM_NOOPENFILEERRORBOX As Long = &H8000&
'WIN32_FIND_DATAW: its size, and where the file's name starts in it (the attributes are at 0).
Private Const FIND_DATA_BYTES As Long = 592
Private Const FIND_NAME_OFFSET As Long = 44
'Another program holds the file for a moment: a scanner, an indexer or Git Bash's ls -l opens a new file briefly
'(0.0.296: the IR file's reopen failed while ls -l looked at it).
Private Const ERROR_SHARING_VIOLATION As Long = 32
Private Const ERROR_LOCK_VIOLATION As Long = 33
Private Const ERROR_ACCESS_DENIED As Long = 5
'The access to delete a file (CreateFileW), which a move onto it needs.
Private Const DELETE_ACCESS As Long = &H10000
'How long the compiler waits in all, over the whole compile, for files other programs hold, and the longest pause
'between two tries (the first is 10 ms, each next one a quarter longer). Agent's decision, 2026-12-22: a scanner may
'hold a large new file for seconds; until then the tries stopped after half a second. One budget for the compile, so a
'file held for good costs 30 s once, not again in the clean-up after it (0.0.296's third fix round: 60.6 s).
Private Const BUSY_LIMIT_MS As Long = 30000
Private Const BUSY_PAUSE_MAX_MS As Long = 250
'Windows' status for a file whose delete waits until another program closes it: on a file system without POSIX deletes
'(FAT, older Windows), DeleteFileW only marks a file another program holds with FILE_SHARE_DELETE, and opening, moving
'or replacing its name fails with error 5 (ERROR_ACCESS_DENIED) until then.
Private Const STATUS_DELETE_PENDING As Long = &HC0000056
'The error code an open or move gives back when it stopped waiting for such a file (Windows' own text: "The file cannot
'be opened because it is in the process of being deleted").
Private Const ERROR_DELETE_PENDING As Long = 303

'How long the start-up check of the output program (HostCheckWritable) waits for another program that holds it: a
'scanner looks at a file for a moment, but a program that is still running holds it until it ends, and the
'edit-compile-run loop must not wait 30 s for that (lead's decision, fourth fix round of 0.0.296).
Private Const CHECK_LIMIT_MS As Long = 2000
'CreateToolhelp32Snapshot's processes; PROCESSENTRY32W as laid out on 64-bit Windows (its size, the process ID at 8,
'szExeFile at 44); OpenProcess's right to ask for a process's image (QueryFullProcessImageNameW).
Private Const TH32CS_SNAPPROCESS As Long = 2
Private Const PROCESS_ENTRY_BYTES As Long = 568
Private Const PROCESS_ENTRY_NAME As Long = 44
Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000&
Private Const FILE_SHARE_ALL As Long = 7
'BY_HANDLE_FILE_INFORMATION: 52 bytes; the volume's serial number at 28, the file's index at 44 (high) and 48 (low).
Private Const FILE_INFO_BYTES As Long = 52

'One compile's waits for files other programs hold (the compiler makes one compile per process today; a compiler that
'later runs compiles on several threads keeps them per compile instead): the milliseconds waited in all (WaitWhileBusy;
'at most BUSY_LIMIT_MS), which only HostNewCompile resets, at the start of each compile; and for the file whose writing,
'moving or check failed last, how long the compiler waited for that file alone and, for the output program, the running
'program that holds it (0: none found), which HostNewCompile resets and OpenForWriting and HostMoveFile reset for each
'file they start on. HostFileErrorText says them.
Private BusyWaitedMs As Long
Private FileWaitedMs As Long
Private FileHolderProcess As Long
'This compile's temporary folder (HostNewTempFolder, without its \ at the end), "" when there is none or it was removed:
'HostEndAfterFault removes it with its files when a fault ends the compile.
Private CompileTempFolder As String
'The host's running child: the process handle of the program HostRunProgram started and has not waited for yet, else
'0. The one place every end of the compile finds it (EndRunningChild). One compile per process, tools one after
'another; a compiler that runs tools on several threads keeps one per thread.
Private RunningProcess As LongPtr
'A run-time error in a routine of the host goes up to Sub Main (VB6's propagation, 0.0.300): a routine whose statement
'can fail for lack of memory has a handler that passes it up with what it was doing (Err.Raise with HOST_FAULT_SOURCE),
'for the message. Until 0.0.300 such a handler ended the compile itself, from deep inside (EndForFault), because the
'self-built compiler skipped a failed statement and an error went up one level only.
'The line WriteLine writes when the message itself cannot be made for lack of memory, as bytes made at the start
'(MakeFixedLine, from HostStart), so that writing it needs no memory: a fixed-size array of the module, which
'lives with the module's variables.
Private Const MEMORY_LINE As String = "Error: There is not memory enough to write a message: the compiler ran out of memory."
Private FixedLine(0 To 127) As Byte
Private FixedLineLength As Long

'Called first in Sub Main, before anything can fail: makes the line written when a message gets no memory (MakeFixedLine).
'Until fix round 4 of 0.0.298 HostGetArguments made it, after LoadUnicodeTables: an error 7 before it ended with no word.
'Also sets the error mode, before any tool is started: the system then shows no box for a DLL a tool cannot load or a
'drive with no disk, and the tools, which inherit the mode, end with their status instead (HostToolNotLoaded). The mode
'the compiler was started with is kept and added to. Until fix round 7 of 0.0.298 the compiler set none: run by a user,
'a tool with a missing DLL showed the system's box, and the compile waited on it until it was closed.
'SEM_NOGPFAULTERRORBOX is not set: a tool that crashes shows no box and the compile ends at once with its status, also
'when Windows Error Reporting is set to ask (seen in UBE Build W11, 0.0.300), and the mode would only stop its reports.
Public Sub HostStart()
  Dim Kept As Long

  Kept = SetErrorMode(SEM_FAILCRITICALERRORS Or SEM_NOOPENFILEERRORBOX)
  Call SetErrorMode((Kept Or SEM_FAILCRITICALERRORS) Or SEM_NOOPENFILEERRORBOX)
  MakeFixedLine
End Sub

'Fills Arguments (from 0) with the command-line arguments after the program's name; returns their number. The line
'is the process's own (GetCommandLineW), split as SplitCommandLine says. Without memory for it: error 7, which goes up
'with "read the command line". Until 0.0.302 it was split by CommandLineToArgvW, which loads shell32.dll: under a small
'commit limit (a 5 MB job) that call gave nothing now and then, which this took as no arguments, so the compiler wrote
'its Usage text instead of the memory message (memory-limits-5, about 1 run in 4), and with a long command line the
'system's loader ended the process (0xC0000409) while loading shell32.dll.
Public Function HostGetArguments(Arguments() As String) As Long
  Dim Pointer As LongPtr
  Dim Length As Long
  Dim Line As String

  On Error GoTo Failed
  Pointer = GetCommandLineW()
  If (Pointer = 0) Then Exit Function
  Length = lstrlenW(Pointer)
  If (Length = 0) Then Exit Function
  Line = String$(Length, 0)
  Call CopyMemory(StrPtr(Line), Pointer, (Length * 2))
  HostGetArguments = SplitCommandLine(Line, Arguments)
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "read the command line"
End Function

'Splits a Windows command line into the arguments after the program's name, by CommandLineToArgvW's rules; returns
'their number, and Arguments (from 0) gets them. The program's name ends at the first character from 1 to 32 (a space, a
'tab, a line feed or any other control character), which is passed over, or, when the line starts with a quote, at
'the next quote. After it, spaces and tabs outside quotes part the arguments. A quote after an
'even number of backslashes (2n) gives n backslashes and starts or ends a quoted part; after an odd number (2n + 1),
'n backslashes and the quote itself; backslashes before anything else stay as they are. In a row of quotes each third
'is a quote itself (so "" inside a quoted part gives one quote and ends that part). Checked against Windows' own
'CommandLineToArgvW (2026-12-24): the same arguments for 200000 random lines of a, b, ", \ and tab, 300000 of a,
'", \, space, tab, line feed, carriage return and the characters 1 and 31, and every one or two characters from 1 to 40
'after a quoted and an unquoted program name and inside an argument; non-ASCII spaces (U+3000, U+00A0) part nothing.
Private Function SplitCommandLine(Line As String, Arguments() As String) As Long
  Dim Length As Long
  Dim Position As Long
  Dim Count As Long
  Dim Code As Long
  Dim Buffer As String
  Dim Used As Long
  Dim Slashes As Long
  Dim Quotes As Long
  Dim Started As Boolean

  Length = Len(Line)
  Position = 1
  'The program's name.
  If (Length > 0) Then
    If (AscW(Mid$(Line, 1, 1)) = 34) Then
      Position = 2
      Do While (Position <= Length)
        Code = AscW(Mid$(Line, Position, 1))
        Position = (Position + 1)
        If (Code = 34) Then Exit Do
      Loop
    Else
      Do While (Position <= Length)
        Code = AscW(Mid$(Line, Position, 1))
        If (Code <= 32) Then Exit Do
        Position = (Position + 1)
      Loop
      If (Position <= Length) Then Position = (Position + 1)
    End If
  End If
  Buffer = String$(Length, 0)
  ReDim Arguments(0 To 0) As String
  Do While (Position <= Length)
    Code = AscW(Mid$(Line, Position, 1))
    If (((Code = 32) Or (Code = 9)) And (Quotes = 0)) Then
      If Started Then
        AddArgument Arguments, Count, Left$(Buffer, Used)
        Started = False
      End If
      Used = 0
      Slashes = 0
      Position = (Position + 1)
    ElseIf (Code = 92) Then
      Started = True
      Used = (Used + 1)
      Mid$(Buffer, Used, 1) = "\"
      Slashes = (Slashes + 1)
      Position = (Position + 1)
    ElseIf (Code = 34) Then
      Started = True
      If ((Slashes Mod 2) = 0) Then
        Used = (Used - (Slashes \ 2))
        Quotes = (Quotes + 1)
      Else
        Used = ((Used - (Slashes \ 2)) - 1)
        Used = (Used + 1)
        Mid$(Buffer, Used, 1) = """"
      End If
      Slashes = 0
      Position = (Position + 1)
      Do While (Position <= Length)
        If (AscW(Mid$(Line, Position, 1)) <> 34) Then Exit Do
        Quotes = (Quotes + 1)
        If (Quotes = 3) Then
          Used = (Used + 1)
          Mid$(Buffer, Used, 1) = """"
          Quotes = 0
        End If
        Position = (Position + 1)
      Loop
      If (Quotes = 2) Then Quotes = 0
    Else
      Started = True
      Used = (Used + 1)
      Mid$(Buffer, Used, 1) = ChrW$(Code)
      Slashes = 0
      Position = (Position + 1)
    End If
  Loop
  If Started Then AddArgument Arguments, Count, Left$(Buffer, Used)
  If (Count > 0) Then ReDim Preserve Arguments(0 To (Count - 1)) As String
  SplitCommandLine = Count
End Function

'Puts Text in Arguments at Count (from 0), making room as needed, and counts it.
Private Sub AddArgument(Arguments() As String, ByRef Count As Long, Text As String)
  If (Count > UBound(Arguments)) Then ReDim Preserve Arguments(0 To ((Count * 2) + 1)) As String
  Arguments(Count) = Text
  Count = (Count + 1)
End Sub

'Writes one line to standard output.
Public Sub HostWriteOutput(ByVal Text As String)
  WriteLine GetStdHandle(STD_OUTPUT_HANDLE), Text
End Sub

'Writes one line to standard error, where all messages go. Text is ByRef, so that the call needs no copy of it (and no
'memory): a message that is made is written, or the fixed line (WriteLine).
Public Sub HostWriteError(Text As String)
  WriteLine GetStdHandle(STD_ERROR_HANDLE), Text
End Sub

'Writes text and a line end to a console (as UTF-16) or to a file or pipe (as UTF-8). Writes nothing without a handle.
'When the line or its bytes get no memory, it writes MEMORY_LINE instead (FixedLine, which needs none), so a message
'is never dropped without a word (0.0.298: the exit code came with no message).
Private Sub WriteLine(ByVal Handle As LongPtr, Text As String)
  Dim Mode As Long
  Dim Written As Long
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Line As String

  On Error GoTo NoMemory
  If ((Handle = 0) Or (Handle = INVALID_HANDLE_VALUE)) Then Exit Sub
  Line = Text & vbCrLf
  If (Len(Line) <> (Len(Text) + 2)) Then
    'The statement above was skipped (no memory for the line).
    WriteFixedLine Handle
    Exit Sub
  End If
  If (GetConsoleMode(Handle, Mode) <> 0) Then
    Call WriteConsoleW(Handle, StrPtr(Line), Len(Line), Written, 0)
  Else
    'Minus a run-time error's number when the bytes could not be made (EncodeUtf8), also when this statement was skipped.
    Count = -7
    Count = EncodeUtf8(Line, Bytes)
    If (Count < 0) Then
      WriteFixedLine Handle
    ElseIf (Count > 0) Then
      Call WriteFile(Handle, VarPtr(Bytes(0)), Count, Written, 0)
    End If
  End If
  Exit Sub

NoMemory:
  WriteFixedLine Handle
End Sub

'Writes MEMORY_LINE (FixedLine, made at the start) to Handle: no memory is needed for it.
Private Sub WriteFixedLine(ByVal Handle As LongPtr)
  Dim Written As Long

  If (FixedLineLength > 0) Then Call WriteFile(Handle, VarPtr(FixedLine(0)), FixedLineLength, Written, 0)
End Sub

'Writes MEMORY_LINE to standard error: Sub Main's handler, when it has no memory even to make its message.
Public Sub HostWriteMemoryLine()
  WriteFixedLine GetStdHandle(STD_ERROR_HANDLE)
End Sub

'Makes FixedLine: MEMORY_LINE and CR LF, as ASCII bytes (called at the start, from HostStart). Without memory
'for it FixedLineLength stays 0 and WriteFixedLine writes nothing.
Private Sub MakeFixedLine()
  Dim Index As Long
  Dim Length As Long

  On Error GoTo NoMemory
  Length = Len(MEMORY_LINE)
  For Index = 1 To Length
    FixedLine(Index - 1) = CByte(AscW(Mid$(MEMORY_LINE, Index, 1)))
  Next Index
  FixedLine(Length) = 13
  FixedLine(Length + 1) = 10
  FixedLineLength = (Length + 2)
  Exit Sub

NoMemory:
  FixedLineLength = 0
End Sub

'Tells whether a path is missing, a file or a folder.
Public Function HostPathKind(ByVal Path As String) As Long
  Dim Attributes As Long

  Attributes = GetFileAttributesW(StrPtr(Path))
  If (Attributes = INVALID_FILE_ATTRIBUTES) Then
    HostPathKind = PATH_MISSING
  ElseIf ((Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0) Then
    HostPathKind = PATH_FOLDER
  Else
    HostPathKind = PATH_FILE
  End If
End Function

'Opens a file for reading to see that it can be read; sets FileIsEmpty. Returns 0 or the system's error code.
Public Function HostCheckReadable(ByVal Path As String, ByRef FileIsEmpty As Boolean) As Long
  Dim Handle As LongPtr
  Dim SizeLow As Long
  Dim SizeHigh As Long
  Dim ErrorCode As Long

  Handle = CreateFileW(StrPtr(Path), GENERIC_READ, (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostCheckReadable = Err.LastDllError
    Exit Function
  End If
  SizeLow = GetFileSize(Handle, SizeHigh)
  If (SizeLow = INVALID_HANDLE_VALUE) Then ErrorCode = Err.LastDllError
  Call CloseHandle(Handle)
  If (ErrorCode <> NO_ERROR) Then
    HostCheckReadable = ErrorCode
    Exit Function
  End If
  FileIsEmpty = ((SizeLow = 0) And (SizeHigh = 0))
  HostCheckReadable = NO_ERROR
End Function

'Opens a file for writing to see that it can be written, without changing it; a file that did not exist
'before is removed again. When another program holds it: a running program whose image it is (Windows lets no one
'write a running program: error 32) fails at once, with that program noted for HostFileErrorText; any other holder (or
'a delete of it that waits for one) is waited for at most CHECK_LIMIT_MS (a scanner; until the third fix round of 0.0.296 a program holding the old output
'for a moment made the compile fail at once, and in that round a running program made it wait 30 s). Returns 0 or the
'system's error code (HostFileErrorText says it).
Public Function HostCheckWritable(ByVal Path As String) As Long
  Dim Handle As LongPtr
  Dim Existed As Boolean
  Dim ErrorCode As Long

  Handle = OpenForWriting(Path, GENERIC_WRITE, OPEN_ALWAYS, ErrorCode, 0)
  If ((Handle = INVALID_HANDLE_VALUE) And (IsBusyError(ErrorCode) Or (ErrorCode = ERROR_DELETE_PENDING))) Then
    If IsBusyError(ErrorCode) Then FileHolderProcess = RunningProgramOf(Path)
    If (FileHolderProcess = 0) Then Handle = OpenForWriting(Path, GENERIC_WRITE, OPEN_ALWAYS, ErrorCode, CHECK_LIMIT_MS)
  End If
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostCheckWritable = ErrorCode
    Exit Function
  End If
  'Read at once: the last call OpenForWriting made was the CreateFileW that opened it.
  Existed = (Err.LastDllError = ERROR_ALREADY_EXISTS)
  Call CloseHandle(Handle)
  If (Not Existed) Then Call DeleteFileW(StrPtr(Path))
  HostCheckWritable = NO_ERROR
End Function

'Returns the system's text for an error code, or the code itself when the system has no text for it.
Public Function HostErrorText(ByVal ErrorCode As Long) As String
  Dim Buffer As String
  Dim Length As Long

  On Error GoTo Failed
  Buffer = String$(1024, 0)
  Length = FormatMessageW((FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS), 0, ErrorCode, 0, StrPtr(Buffer), Len(Buffer), 0)
  Buffer = Left$(Buffer, Length)
  Do While (Len(Buffer) > 0)
    If ((Right$(Buffer, 1) <> vbCr) And (Right$(Buffer, 1) <> vbLf) And (Right$(Buffer, 1) <> " ")) Then Exit Do
    Buffer = Left$(Buffer, (Len(Buffer) - 1))
  Loop
  If (Len(Buffer) = 0) Then Buffer = "system error " & CStr(ErrorCode) & "."
  HostErrorText = Buffer
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "read the system's text for an error"
End Function

'Returns the text for the error code of the file the compiler wrote, moved or checked last (OpenForWriting,
'HostMoveFile, HostCheckWritable): for the output program a running program holds, says that the program is still
'running; for one another program held until the compiler stopped waiting, says so and how long the compiler waited
'for that file (FileWaitedMs; until the fourth fix round of 0.0.296 it said the compile's wait in all), and when the
'compile's 30 s for such waits were used up; else the system's text (HostErrorText).
Public Function HostFileErrorText(ByVal ErrorCode As Long) As String
  Dim Waited As String

  Waited = "waited " & CStr((FileWaitedMs + 500) \ 1000) & " s"
  If ((BusyWaitedMs >= BUSY_LIMIT_MS) And (FileWaitedMs < BUSY_LIMIT_MS)) Then Waited = Waited & ", and the compile's " & CStr(BUSY_LIMIT_MS \ 1000) & " s for files other programs hold are used up"
  If (IsBusyError(ErrorCode) And (FileHolderProcess <> 0)) Then
    HostFileErrorText = "the program is still running and Windows lets no one replace it (process " & CStr(FileHolderProcess) & "); close it and compile again"
  ElseIf IsBusyError(ErrorCode) Then
    HostFileErrorText = "it is held by another program; " & Waited & " (" & HostErrorText(ErrorCode) & ")"
  ElseIf (ErrorCode = ERROR_DELETE_PENDING) Then
    HostFileErrorText = "it is being deleted, and another program still holds it; " & Waited
  Else
    HostFileErrorText = HostErrorText(ErrorCode)
  End If
End Function

'Starts a compile's waits for files other programs hold afresh (BusyWaitedMs and the last file's wait and holder):
'called once at the start of each compile.
Public Sub HostNewCompile()
  BusyWaitedMs = 0
  FileWaitedMs = 0
  FileHolderProcess = 0
End Sub

'Notes that the compile ran out of memory (CaughtErrorText). The Linux host keeps the messages then, to start the
'compile once more when more memory has become free (HostRetryCompile); Windows needs nothing: its commit limit already
'counts all the memory and the page file, and the compiler sets no bound of its own to raise.
Public Sub HostNoteOutOfMemory()
End Sub

'Called with the compile's exit code before the compiler ends (Sub Main). The Linux host may start a compile that ran
'out of memory once more there (its HostRetryCompile); the Windows host has no bound of its own, so it does nothing.
Public Sub HostRetryCompile(ByVal ExitCode As Long)
End Sub

'Looks for a running program whose image is the file Path (the output program, still running from the last compile:
'Windows refuses to write it, error 32). The file's identity decides (its volume and file index): first among the
'processes whose program file has the name Path ends in (CreateToolhelp32Snapshot), then among all the others, so a
'path in its short form (SLEEPE~1.EXE), a hard link or any other name of the same file is found too (fifth fix round of
'0.0.296: until then only the name was looked at, and a short path made the compile wait 2 s and blame "another
'program"). Returns its process ID, or 0 when none is found (or Windows does not tell).
Private Function RunningProgramOf(ByVal Path As String) As Long
  Dim Serial As Long
  Dim IndexHigh As Long
  Dim IndexLow As Long
  Dim EntrySize As Long
  Dim BaseName As String
  Dim Position As Long
  Dim Snapshot As LongPtr
  Dim Entry() As Byte
  Dim More As Long
  Dim ExeName As String
  Dim Process As Long
  Dim Pass As Long
  Dim SameName As Boolean

  On Error GoTo Failed
  If Not FileIdentity(Path, Serial, IndexHigh, IndexLow) Then Exit Function
  For Position = Len(Path) To 1 Step -1
    If ((Mid$(Path, Position, 1) = "\") Or (Mid$(Path, Position, 1) = "/") Or (Mid$(Path, Position, 1) = ":")) Then Exit For
  Next Position
  BaseName = LCase$(Mid$(Path, (Position + 1)))
  Snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
  If (Snapshot = INVALID_HANDLE_VALUE) Then Exit Function
  ReDim Entry(0 To (PROCESS_ENTRY_BYTES - 1)) As Byte
  'Pass 1: the processes of the same name (quick, the usual case); pass 2: every other process.
  For Pass = 1 To 2
    EntrySize = PROCESS_ENTRY_BYTES
    Call CopyMemory(VarPtr(Entry(0)), VarPtr(EntrySize), 4)
    More = Process32FirstW(Snapshot, VarPtr(Entry(0)))
    Do While (More <> 0)
      ExeName = String$(260, 0)
      Call CopyMemory(StrPtr(ExeName), VarPtr(Entry(PROCESS_ENTRY_NAME)), 520)
      If (InStr(ExeName, vbNullChar) > 0) Then ExeName = Left$(ExeName, (InStr(ExeName, vbNullChar) - 1))
      SameName = (LCase$(ExeName) = BaseName)
      If (SameName = (Pass = 1)) Then
        Call CopyMemory(VarPtr(Process), VarPtr(Entry(8)), 4)
        If ProcessImageIs(Process, Serial, IndexHigh, IndexLow) Then
          RunningProgramOf = Process
          Exit Do
        End If
      End If
      More = Process32NextW(Snapshot, VarPtr(Entry(0)))
    Loop
    If (RunningProgramOf <> 0) Then Exit For
  Next Pass
  Call CloseHandle(Snapshot)
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "find the program that holds the output"
End Function

'Tells whether the program file of the process Process is the file of the identity Serial, IndexHigh and IndexLow
'(QueryFullProcessImageNameW, then FileIdentity). False when Windows does not tell.
Private Function ProcessImageIs(ByVal Process As Long, ByVal Serial As Long, ByVal IndexHigh As Long, ByVal IndexLow As Long) As Boolean
  Dim Handle As LongPtr
  Dim Image As String
  Dim Size As Long
  Dim FoundSerial As Long
  Dim FoundHigh As Long
  Dim FoundLow As Long

  On Error GoTo Failed
  Handle = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, Process)
  If (Handle = 0) Then Exit Function
  Image = String$(PATH_BUFFER, 0)
  Size = PATH_BUFFER
  If (QueryFullProcessImageNameW(Handle, 0, StrPtr(Image), Size) <> 0) Then
    If FileIdentity(Left$(Image, Size), FoundSerial, FoundHigh, FoundLow) Then
      ProcessImageIs = ((FoundSerial = Serial) And (FoundHigh = IndexHigh) And (FoundLow = IndexLow))
    End If
  End If
  Call CloseHandle(Handle)
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "find the program that holds the output"
End Function

'Reads which file Path is (its volume's serial number and its file index, high and low), opened without asking for any
'access, so a running program or a file others hold can be read too. False when it cannot be opened.
Private Function FileIdentity(ByVal Path As String, ByRef Serial As Long, ByRef IndexHigh As Long, ByRef IndexLow As Long) As Boolean
  Dim Handle As LongPtr
  Dim Info() As Byte

  On Error GoTo Failed
  Handle = CreateFileW(StrPtr(Path), 0, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
  If (Handle = INVALID_HANDLE_VALUE) Then Exit Function
  ReDim Info(0 To (FILE_INFO_BYTES - 1)) As Byte
  If (GetFileInformationByHandle(Handle, VarPtr(Info(0))) <> 0) Then
    Call CopyMemory(VarPtr(Serial), VarPtr(Info(28)), 4)
    Call CopyMemory(VarPtr(IndexHigh), VarPtr(Info(44)), 4)
    Call CopyMemory(VarPtr(IndexLow), VarPtr(Info(48)), 4)
    FileIdentity = True
  End If
  Call CloseHandle(Handle)
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "find the program that holds the output"
End Function

'Reads a whole file into Bytes (from 0) and sets Count. Returns 0 or the system's error code.
Public Function HostReadFile(ByVal Path As String, Bytes() As Byte, ByRef Count As Long) As Long
  Dim Handle As LongPtr
  Dim SizeLow As Long
  Dim SizeHigh As Long
  Dim Done As Long
  Dim Chunk As Long
  Dim ErrorCode As Long

  On Error GoTo Failed
  Count = 0
  Handle = CreateFileW(StrPtr(Path), GENERIC_READ, (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostReadFile = Err.LastDllError
    Exit Function
  End If
  SizeLow = GetFileSize(Handle, SizeHigh)
  If ((SizeLow = INVALID_HANDLE_VALUE) And (Err.LastDllError <> NO_ERROR)) Then
    ErrorCode = Err.LastDllError
  ElseIf ((SizeHigh <> 0) Or (SizeLow < 0) Or (SizeLow > &H40000000)) Then
    ErrorCode = ERROR_FILE_TOO_LARGE   'over 1 GB: as the seed, whose callers count in a Long
  ElseIf (SizeLow > 0) Then
    ReDim Bytes(0 To (SizeLow - 1)) As Byte
    Do While (Count < SizeLow)
      Chunk = (SizeLow - Count)
      If (Chunk > READ_CHUNK) Then Chunk = READ_CHUNK
      If (ReadFile(Handle, VarPtr(Bytes(Count)), Chunk, Done, 0) = 0) Then
        ErrorCode = Err.LastDllError
        Exit Do
      End If
      If (Done = 0) Then Exit Do
      Count = (Count + Done)
    Loop
  End If
  Call CloseHandle(Handle)
  HostReadFile = ErrorCode
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "read a file"
End Function

'Writes Count bytes to a file, replacing it. Returns 0 or the system's error code.
Public Function HostWriteFile(ByVal Path As String, Bytes() As Byte, ByVal Count As Long) As Long
  Dim Handle As LongPtr
  Dim Done As Long
  Dim ErrorCode As Long

  On Error GoTo Failed
  Handle = OpenForWriting(Path, GENERIC_WRITE, CREATE_ALWAYS, ErrorCode, BUSY_LIMIT_MS)
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostWriteFile = ErrorCode
    Exit Function
  End If
  If (Count > 0) Then
    If (WriteFile(Handle, VarPtr(Bytes(0)), Count, Done, 0) = 0) Then
      ErrorCode = Err.LastDllError
    ElseIf (Done <> Count) Then
      ErrorCode = ERROR_FILE_TOO_LARGE
    End If
  End If
  Call CloseHandle(Handle)
  HostWriteFile = ErrorCode
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "write a file"
End Function

'Adds Count bytes to the end of a file, making it when it is not there (the String constants' data, modEmit:
'WriteStreamedStrings). Returns 0 or the system's error code.
Public Function HostAppendFile(ByVal Path As String, Bytes() As Byte, ByVal Count As Long) As Long
  Dim Handle As LongPtr
  Dim Done As Long
  Dim ErrorCode As Long

  On Error GoTo Failed
  Handle = OpenForWriting(Path, FILE_APPEND_DATA, OPEN_ALWAYS, ErrorCode, BUSY_LIMIT_MS)
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostAppendFile = ErrorCode
    Exit Function
  End If
  If (Count > 0) Then
    If (WriteFile(Handle, VarPtr(Bytes(0)), Count, Done, 0) = 0) Then
      ErrorCode = Err.LastDllError
    ElseIf (Done <> Count) Then
      ErrorCode = ERROR_FILE_TOO_LARGE
    End If
  End If
  Call CloseHandle(Handle)
  HostAppendFile = ErrorCode
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "write a file"
End Function

'Writes text to a file as UTF-8, replacing it. Returns 0 or the system's error code. Windows converts the text (a lone
'surrogate becomes U+FFFD, as in EncodeUtf8): one character at a time took seconds for a long program's IR.
Public Function HostWriteTextFile(ByVal Path As String, ByVal Text As String) As Long
  Dim Bytes() As Byte
  Dim Count As Long

  On Error GoTo Failed
  If (Len(Text) > 0) Then
    Count = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Text), Len(Text), 0, 0, 0, 0)
    If (Count > 0) Then
      ReDim Bytes(0 To (Count - 1)) As Byte
      Count = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Text), Len(Text), VarPtr(Bytes(0)), Count, 0, 0)
    End If
  End If
  HostWriteTextFile = HostWriteFile(Path, Bytes, Count)
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "write a file"
End Function

'Writes the texts in Parts, one after the other, to a file as UTF-8, replacing it, without joining them into one
'String: a long program's IR is pieces of tens of MB, and a String constant's data many pieces (T45 item 9), and each
'joined copy costs that much again (the 32-bit seed's 2 GB: a program of 2000 Functions failed with "Out of string
'space", 2026-12-16). Each piece is converted and written in turn (since 0.0.295; until then all into one block of
'bytes). Returns 0 or the system's error code, or minus the number of a run-time error (without memory
'for a piece's bytes: -7, or -14 in VB6), which WriteBuildFile reports as such (0.0.295).
Public Function HostWriteTextParts(ByVal Path As String, Parts() As String) As Long
  HostWriteTextParts = WriteTextParts(Path, Parts, False)
End Function

'Adds the texts in Parts, one after the other, as UTF-8 to the end of a file HostWriteTextParts wrote (a String
'constant's data in pieces, written after the rest of the IR: modEmit, WriteStreamedStrings; 0.0.295). Returns 0 or the
'system's error code, or minus the number of a run-time error, as HostWriteTextParts.
Public Function HostAppendTextParts(ByVal Path As String, Parts() As String) As Long
  HostAppendTextParts = WriteTextParts(Path, Parts, True)
End Function

'Writes Parts to a file as HostWriteTextParts says, replacing it, or after its end when Append is True.
Private Function WriteTextParts(ByVal Path As String, Parts() As String, ByVal Append As Boolean) As Long
  Dim Bytes() As Byte
  Dim Handle As LongPtr
  Dim Index As Long
  Dim Size As Long
  Dim Done As Long
  Dim ErrorCode As Long

  If Append Then
    Handle = OpenForWriting(Path, FILE_APPEND_DATA, OPEN_EXISTING, ErrorCode, BUSY_LIMIT_MS)
  Else
    Handle = OpenForWriting(Path, GENERIC_WRITE, CREATE_ALWAYS, ErrorCode, BUSY_LIMIT_MS)
  End If
  If (Handle = INVALID_HANDLE_VALUE) Then
    WriteTextParts = ErrorCode
    Exit Function
  End If
  On Error GoTo Failed
  For Index = LBound(Parts) To UBound(Parts)
    If (Len(Parts(Index)) > 0) Then
      Size = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Parts(Index)), Len(Parts(Index)), 0, 0, 0, 0)
      If (Size <= 0) Then
        ErrorCode = Err.LastDllError
        Exit For
      End If
      ReDim Bytes(0 To (Size - 1)) As Byte
      Size = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Parts(Index)), Len(Parts(Index)), VarPtr(Bytes(0)), Size, 0, 0)
      If (Size <= 0) Then
        ErrorCode = Err.LastDllError
        Exit For
      End If
      If (WriteFile(Handle, VarPtr(Bytes(0)), Size, Done, 0) = 0) Then
        ErrorCode = Err.LastDllError
        Exit For
      ElseIf (Done <> Size) Then
        ErrorCode = ERROR_FILE_TOO_LARGE
        Exit For
      End If
    End If
  Next Index
  Call CloseHandle(Handle)
  WriteTextParts = ErrorCode
  Exit Function

Failed:
  'A run-time error (no memory for a piece's bytes: 7, or 14 in VB6; any other is a fault in UBE): minus its number,
  'which WriteBuildFile reports, with what it was writing (it is returned, not raised: WriteBuildFile names the file).
  ErrorCode = Err.Number
  Call CloseHandle(Handle)
  WriteTextParts = -ErrorCode
End Function

'Opens Path to write it with Access and Disposition, letting other programs read it meanwhile (a scanner, an indexer,
'ls -l); while another program holds it (or a delete of it waits for one), tries again for at most LimitMs while the
'compile's 30 seconds last (WaitWhileBusy; 0: one try). Returns the handle, or INVALID_HANDLE_VALUE with the system's
'error code in ErrorCode (ERROR_DELETE_PENDING when it stopped waiting for a delete) and its wait in FileWaitedMs.
Private Function OpenForWriting(ByVal Path As String, ByVal Access As Long, ByVal Disposition As Long, ByRef ErrorCode As Long, ByVal LimitMs As Long) As LongPtr
  Dim Waited As Long

  FileWaitedMs = 0
  FileHolderProcess = 0
  Do
    OpenForWriting = CreateFileW(StrPtr(Path), Access, FILE_SHARE_READ, 0, Disposition, FILE_ATTRIBUTE_NORMAL, 0)
    If (OpenForWriting <> INVALID_HANDLE_VALUE) Then
      ErrorCode = 0
      Exit Function
    End If
    ErrorCode = Err.LastDllError
    If IsDeletePending(ErrorCode) Then
      ErrorCode = ERROR_DELETE_PENDING
    ElseIf (Not IsBusyError(ErrorCode)) Then
      Exit Function
    End If
    If (Not WaitWhileBusy(Waited, LimitMs)) Then Exit Do
    FileWaitedMs = Waited
  Loop
End Function

'Tells whether a system error code says that another program holds the file for the moment.
Private Function IsBusyError(ByVal ErrorCode As Long) As Boolean
  IsBusyError = ((ErrorCode = ERROR_SHARING_VIOLATION) Or (ErrorCode = ERROR_LOCK_VIOLATION))
End Function

'Tells whether another program holds the file Path so that it cannot be replaced: opening it to delete it (as a move
'onto it must), sharing nothing, fails with a sharing violation while any other program has it open. Measured
'2026-12-22 on Windows 11: MoveFileExW onto a file a reader holds gives error 5 (STATUS_ACCESS_DENIED), the same as onto
'a read-only file, also when the reader shares read, write and delete; this open fails with error 32 for every such
'reader (the one sharing delete too), opens a read-only file or one nobody holds, and gives error 5 for a file without
'delete rights and a folder (sixth fix round of 0.0.296: until then it shared read and write, and a reader sharing
'delete, as scanners and indexers do, made the compile fail at once with "Access denied").
Private Function IsHeldByAnother(ByVal Path As String) As Boolean
  Dim Handle As LongPtr

  Handle = CreateFileW(StrPtr(Path), DELETE_ACCESS, 0, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
  If (Handle = INVALID_HANDLE_VALUE) Then
    IsHeldByAnother = IsBusyError(Err.LastDllError)
  Else
    Call CloseHandle(Handle)
  End If
End Function

'Tells whether a system error code (5) says that the file's delete waits until another program closes it
'(STATUS_DELETE_PENDING); read at once after the call that failed.
Private Function IsDeletePending(ByVal ErrorCode As Long) As Boolean
  If (ErrorCode = ERROR_ACCESS_DENIED) Then IsDeletePending = (RtlGetLastNtStatus() = STATUS_DELETE_PENDING)
End Function

'Waits before the next try at a file another program holds (Waited: the milliseconds waited for it so far, which it
'adds to), 10 ms the first time, each next pause a quarter longer up to BUSY_PAUSE_MAX_MS. Returns False, without
'waiting, once it has waited LimitMs for this file, or the compile has waited BUSY_LIMIT_MS in all (BusyWaitedMs): one
'bounded wait for the whole compile.
Private Function WaitWhileBusy(ByRef Waited As Long, ByVal LimitMs As Long) As Boolean
  Dim Pause As Long

  If ((BusyWaitedMs >= BUSY_LIMIT_MS) Or (Waited >= LimitMs)) Then Exit Function
  Pause = (10 + (Waited \ 4))
  If (Pause > BUSY_PAUSE_MAX_MS) Then Pause = BUSY_PAUSE_MAX_MS
  If (Pause > (BUSY_LIMIT_MS - BusyWaitedMs)) Then Pause = (BUSY_LIMIT_MS - BusyWaitedMs)
  If (Pause > (LimitMs - Waited)) Then Pause = (LimitMs - Waited)
  Sleep Pause
  Waited = (Waited + Pause)
  BusyWaitedMs = (BusyWaitedMs + Pause)
  WaitWhileBusy = True
End Function

'Converts bytes in the machine's code page into text.
Public Function HostCodePageToText(Bytes() As Byte, ByVal Count As Long) As String
  Dim Length As Long
  Dim Text As String

  On Error GoTo Failed
  If (Count = 0) Then Exit Function
  Length = MultiByteToWideChar(CP_ACP, 0, VarPtr(Bytes(0)), Count, 0, 0)
  If (Length <= 0) Then Exit Function
  Text = String$(Length, 0)
  Length = MultiByteToWideChar(CP_ACP, 0, VarPtr(Bytes(0)), Count, StrPtr(Text), Length)
  HostCodePageToText = Left$(Text, Length)
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "read text in the code page"
End Function

'Deletes a file; a file that does not exist is no error. While another program holds it, tries again while the
'compile's 30 seconds last (WaitWhileBusy: after a compile that already waited them, it does not wait again; the next
'compile's HostNewTempFolder removes what is left). One whose delete already waits for another program counts as deleted.
Public Sub HostDeleteFile(ByVal Path As String)
  Dim Waited As Long

  Do
    If (DeleteFileW(StrPtr(Path)) <> 0) Then Exit Sub
    If (Not IsBusyError(Err.LastDllError)) Then Exit Sub
    If (Not WaitWhileBusy(Waited, BUSY_LIMIT_MS)) Then Exit Do
  Loop
End Sub

'Moves a file to Target, replacing a file there, also onto another drive (it is copied then). Returns 0 or the
'system's error code (ERROR_DELETE_PENDING when it stopped waiting for a delete; HostFileErrorText says it); Target is
'untouched when it fails. While another program holds either file, tries again while the compile's 30 seconds last
'(also while the delete of a file it replaces waits for one). MoveFileExW gives error 5 (access denied) when another
'program holds the file it replaces, as for a read-only one; IsHeldByAnother tells the two apart (fifth fix round of
'0.0.296: until then a scanner holding the old output at the move made the compile fail at once with "Access denied").
Public Function HostMoveFile(ByVal Source As String, ByVal Target As String) As Long
  Dim Waited As Long
  Dim ErrorCode As Long

  FileWaitedMs = 0
  FileHolderProcess = 0
  Do
    If (MoveFileExW(StrPtr(Source), StrPtr(Target), (MOVEFILE_REPLACE_EXISTING Or MOVEFILE_COPY_ALLOWED)) <> 0) Then
      HostMoveFile = 0
      Exit Function
    End If
    ErrorCode = Err.LastDllError
    If IsDeletePending(ErrorCode) Then
      ErrorCode = ERROR_DELETE_PENDING
    ElseIf (ErrorCode = ERROR_ACCESS_DENIED) Then
      If IsHeldByAnother(Target) Then ErrorCode = ERROR_SHARING_VIOLATION
    End If
    If ((ErrorCode <> ERROR_DELETE_PENDING) And (Not IsBusyError(ErrorCode))) Then
      HostMoveFile = ErrorCode
      Exit Function
    End If
    HostMoveFile = ErrorCode
    If (Not WaitWhileBusy(Waited, BUSY_LIMIT_MS)) Then Exit Do
    FileWaitedMs = Waited
  Loop
End Function

'Creates a new, empty folder for temporary files and returns its path with \ at the end ("" when it fails).
Public Function HostNewTempFolder() As String
  Dim Buffer As String
  Dim Length As Long
  Dim Path As String
  Dim Attempt As Long

  On Error GoTo Failed
  Buffer = String$(1024, 0)
  Length = GetTempPathW(Len(Buffer), StrPtr(Buffer))
  If ((Length <= 0) Or (Length > Len(Buffer))) Then Exit Function
  Buffer = Left$(Buffer, Length)
  RemoveLeftFolders Buffer
  For Attempt = 1 To 100
    Path = Buffer & "ube-" & CStr(GetCurrentProcessId()) & "-" & Hex$(GetTickCount()) & "-" & CStr(Attempt)
    If (CreateDirectoryW(StrPtr(Path), 0) <> 0) Then
      CompileTempFolder = Path
      HostNewTempFolder = Path & "\"
      Exit Function
    End If
  Next Attempt
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "make the temporary folder"
End Function

'Removes the work folders that stopped compilers left in Temp (the temporary folder, ending in \): a compiler
'that is stopped, by the user or a time limit, cannot remove its own. Only folders named as HostNewTempFolder
'names them, ube-<process>-<hex>-<n>, whose process has ended, and only when they hold files alone.
Private Sub RemoveLeftFolders(ByVal Temp As String)
  Dim Data() As Byte
  Dim Search As LongPtr
  Dim Found As String
  Dim Pattern As String

  On Error GoTo Failed
  ReDim Data(0 To (FIND_DATA_BYTES - 1)) As Byte
  Pattern = Temp & "ube-*"
  Search = FindFirstFileW(StrPtr(Pattern), VarPtr(Data(0)))
  If (Search = INVALID_HANDLE_VALUE) Then Exit Sub
  Do
    If ((FoundAttributes(Data) And FILE_ATTRIBUTE_DIRECTORY) <> 0) Then
      Found = FoundName(Data)
      If IsLeftFolder(Found) Then RemoveLeftFolder Temp & Found
    End If
    If (FindNextFileW(Search, VarPtr(Data(0))) = 0) Then Exit Do
  Loop
  Call FindClose(Search)
  Exit Sub

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "remove folders stopped compilers left"
End Sub

'Returns the attributes of the file FindFirstFileW or FindNextFileW found (Data holds its WIN32_FIND_DATAW).
Private Function FoundAttributes(Data() As Byte) As Long
  Dim Attributes As Long

  Call CopyMemory(VarPtr(Attributes), VarPtr(Data(0)), 4&)
  FoundAttributes = Attributes
End Function

'Returns the name of the file FindFirstFileW or FindNextFileW found (Data holds its WIN32_FIND_DATAW).
Private Function FoundName(Data() As Byte) As String
  Dim Length As Long
  Dim Text As String

  On Error GoTo Failed
  Length = lstrlenW(VarPtr(Data(FIND_NAME_OFFSET)))
  If (Length <= 0) Then Exit Function
  Text = String$(Length, 0)
  Call CopyMemory(StrPtr(Text), VarPtr(Data(FIND_NAME_OFFSET)), (Length * 2&))
  FoundName = Text
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "remove folders stopped compilers left"
End Function

'Tells whether Found is the name of a compiler's work folder (ube-<process>-<hex>-<n>, as HostNewTempFolder
'makes it) whose process has ended. A run-time error (no memory for a piece of the name: error 7) keeps the folder
'(False): until fix round 6 of 0.0.298 the statement was skipped, Process stayed 0, which no running process has, and
'the folder of a compiler still running could be removed.
Private Function IsLeftFolder(ByVal Found As String) As Boolean
  Dim Position As Long
  Dim Process As Long

  On Error GoTo Failed
  If (Left$(Found, 4) <> "ube-") Then Exit Function
  Position = 5
  If Not SkipDigits(Found, Position, False, 9) Then Exit Function
  Process = CLng(Mid$(Found, 5, (Position - 5)))
  If (Mid$(Found, Position, 1) <> "-") Then Exit Function
  Position = (Position + 1)
  If Not SkipDigits(Found, Position, True, 8) Then Exit Function
  If (Mid$(Found, Position, 1) <> "-") Then Exit Function
  Position = (Position + 1)
  If Not SkipDigits(Found, Position, False, 3) Then Exit Function
  If (Position <= Len(Found)) Then Exit Function
  If (Process = GetCurrentProcessId()) Then Exit Function
  IsLeftFolder = Not IsProcessRunning(Process)
  Exit Function

Failed:
  IsLeftFolder = False
End Function

'Moves Position past the digits (hexadecimal ones too when IsHex) of Text that start there; tells whether there
'were 1 to Most of them. A run-time error gives False.
Private Function SkipDigits(ByVal Text As String, ByRef Position As Long, ByVal IsHex As Boolean, ByVal Most As Long) As Boolean
  Dim Start As Long
  Dim Code As Long

  On Error GoTo Failed
  Start = Position
  Do While (Position <= Len(Text))
    Code = Asc(Mid$(Text, Position, 1))
    If Not (((Code >= 48) And (Code <= 57)) Or (IsHex And (Code >= 65) And (Code <= 70))) Then Exit Do
    Position = (Position + 1)
  Loop
  SkipDigits = ((Position > Start) And ((Position - Start) <= Most))
  Exit Function

Failed:
  SkipDigits = False
End Function

'Tells whether the process with the number Process is running. One Windows cannot open for lack of rights
'counts as running; only a number no process has, or a process that has ended, is not.
Private Function IsProcessRunning(ByVal Process As Long) As Boolean
  Dim Handle As LongPtr

  Handle = OpenProcess(SYNCHRONIZE, 0&, Process)
  If (Handle = 0) Then
    IsProcessRunning = (Err.LastDllError <> ERROR_INVALID_PARAMETER)
    Exit Function
  End If
  IsProcessRunning = (WaitForSingleObject(Handle, 0&) <> WAIT_OBJECT_0)
  Call CloseHandle(Handle)
End Function

'Removes the folder Path with the files in it; one with a folder inside is not a compiler's and is kept, and
'so is one whose files cannot be deleted.
Private Sub RemoveLeftFolder(ByVal Path As String)
  Dim Data() As Byte
  Dim Search As LongPtr
  Dim Found As String
  Dim Pass As Long
  Dim Pattern As String
  Dim File As String

  On Error GoTo Failed
  ReDim Data(0 To (FIND_DATA_BYTES - 1)) As Byte
  Pattern = Path & "\*"
  'First look for a folder inside, then delete the files.
  For Pass = 1 To 2
    Search = FindFirstFileW(StrPtr(Pattern), VarPtr(Data(0)))
    If (Search = INVALID_HANDLE_VALUE) Then Exit Sub
    Do
      Found = FoundName(Data)
      If ((FoundAttributes(Data) And FILE_ATTRIBUTE_DIRECTORY) <> 0) Then
        If ((Found <> ".") And (Found <> "..")) Then
          Call FindClose(Search)
          Exit Sub
        End If
      ElseIf (Pass = 2) Then
        File = Path & "\" & Found
        Call DeleteFileW(StrPtr(File))
      End If
      If (FindNextFileW(Search, VarPtr(Data(0))) = 0) Then Exit Do
    Loop
    Call FindClose(Search)
  Next Pass
  Call RemoveDirectoryW(StrPtr(Path))
  Exit Sub

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "remove folders stopped compilers left"
End Sub

'Removes an empty folder. While another program holds it, tries again while the compile's 30 seconds last. A folder still holding
'a file whose delete waits for another program (error 145) is left; the next compile's HostNewTempFolder removes it.
Public Sub HostRemoveFolder(ByVal Path As String)
  Dim Waited As Long

  If ((Len(CompileTempFolder) > 0) And ((Path = CompileTempFolder) Or (Path = (CompileTempFolder & "\")))) Then CompileTempFolder = ""
  Do
    If (RemoveDirectoryW(StrPtr(Path)) <> 0) Then Exit Sub
    If (Not IsBusyError(Err.LastDllError)) Then Exit Sub
    If (Not WaitWhileBusy(Waited, BUSY_LIMIT_MS)) Then Exit Do
  Loop
End Sub

'Returns the value of an environment variable ("" when it is not set).
Public Function HostEnvironment(ByVal Name As String) As String
  Dim Buffer As String
  Dim Length As Long

  On Error GoTo Failed
  Buffer = String$(1024, 0)
  Length = GetEnvironmentVariableW(StrPtr(Name), StrPtr(Buffer), Len(Buffer))
  If ((Length > 0) And (Length < Len(Buffer))) Then HostEnvironment = Left$(Buffer, Length)
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "read an environment variable"
End Function

'Runs a program hidden, waits for it and collects what it writes to standard output and error. Sets
'ExitCode and Output. WorkFolder is the folder it runs in (LLVM's tools are given names of files there: a path
'with a % in it, such as a temporary folder's, made them fail). Returns 0, the system's error code when the program
'could not be started, or minus the number of a run-time error (without memory for its output or its text: -7; RunTool
'says it), as the Linux host does.
Public Function HostRunProgram(ByVal ProgramPath As String, ByVal Arguments As String, ByVal WorkFolder As String, ByRef ExitCode As Long, ByRef Output As String) As Long
  Dim Security As SECURITY_ATTRIBUTES
  Dim Startup As STARTUPINFO
  Dim Process As PROCESS_INFORMATION
  Dim ReadEnd As LongPtr
  Dim WriteEnd As LongPtr
  Dim CommandLine As String
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Done As Long
  Dim ErrorCode As Long

  On Error GoTo Failed
  Output = ""
  ExitCode = -1
  Security.nLength = LenB(Security)
  Security.bInheritHandle = 1
  If (CreatePipe(ReadEnd, WriteEnd, VarPtr(Security), 0) = 0) Then
    HostRunProgram = Err.LastDllError
    Exit Function
  End If
  Call SetHandleInformation(ReadEnd, HANDLE_FLAG_INHERIT, 0)

  Startup.cb = LenB(Startup)
  Startup.dwFlags = STARTF_USESTDHANDLES
  Startup.hStdInput = 0
  Startup.hStdOutput = WriteEnd
  Startup.hStdError = WriteEnd
  CommandLine = """" & ProgramPath & """ " & Arguments & vbNullChar
  If (CreateProcessW(StrPtr(ProgramPath), StrPtr(CommandLine), 0, 0, 1, CREATE_NO_WINDOW, 0, StrPtr(WorkFolder), VarPtr(Startup), VarPtr(Process)) = 0) Then
    ErrorCode = Err.LastDllError
    Call CloseHandle(ReadEnd)
    Call CloseHandle(WriteEnd)
    HostRunProgram = ErrorCode
    Exit Function
  End If
  Call CloseHandle(WriteEnd)
  WriteEnd = 0
  Call CloseHandle(Process.hThread)
  Process.hThread = 0
  'From here until it is waited for, the started program is the host's running child: whatever ends the compile ends
  'it first (EndRunningChild).
  RunningProcess = Process.hProcess
  Process.hProcess = 0

  ReDim Bytes(0 To (READ_CHUNK - 1)) As Byte
  Do
    If ((Count + READ_CHUNK) > (UBound(Bytes) + 1)) Then ReDim Preserve Bytes(0 To (((UBound(Bytes) + 1) * 2) - 1)) As Byte
    If (ReadFile(ReadEnd, VarPtr(Bytes(Count)), READ_CHUNK, Done, 0) = 0) Then Exit Do
    If (Done = 0) Then Exit Do
    Count = (Count + Done)
  Loop
  Call CloseHandle(ReadEnd)
  ReadEnd = 0

  Call WaitForSingleObject(RunningProcess, INFINITE)
  Call GetExitCodeProcess(RunningProcess, ExitCode)
  Call CloseHandle(RunningProcess)
  RunningProcess = 0
  Output = HostCodePageToText(Bytes, Count)
  HostRunProgram = NO_ERROR
  Exit Function

Failed:
  'A run-time error (no memory for the command line or the output: 7; any other is a fault in UBE): the pipe is closed,
  'a started program is ended and waited for, its handles are closed, and minus the error's number is returned (an error
  'is returned, not raised: RunTool names the tool in its message). Until 0.0.298 the compiler ended at once
  'here, and the program kept running with its handles open and the temporary folder left behind.
  ErrorCode = Err.Number
  If (WriteEnd <> 0) Then Call CloseHandle(WriteEnd)
  If (ReadEnd <> 0) Then Call CloseHandle(ReadEnd)
  If (Process.hThread <> 0) Then Call CloseHandle(Process.hThread)
  EndRunningChild
  ExitCode = -1
  Output = ""
  HostRunProgram = -ErrorCode
End Function

'Ends the host's running child, the program HostRunProgram started and has not waited for yet (RunningProcess), and
'waits for it: called by HostRunProgram's handler and by every end of the compile after a fault (HostEndAfterFault)
'before the temporary folder is removed, so that no clang or lld-link is left running
'(fix round 5 of 0.0.298). Needs no memory.
Private Sub EndRunningChild()
  Dim Child As LongPtr

  If (RunningProcess = 0) Then Exit Sub
  Child = RunningProcess
  RunningProcess = 0
  Call TerminateProcess(Child, 1)
  Call WaitForSingleObject(Child, INFINITE)
  Call CloseHandle(Child)
End Sub

'Tells whether an error code HostRunProgram gave means that the system had no memory left to start the program
'(ERROR_NOT_ENOUGH_MEMORY 8, ERROR_OUTOFMEMORY 14, ERROR_COMMITMENT_LIMIT 1455): RunTool then says so, with exit code 2.
Public Function HostIsMemoryError(ByVal ErrorCode As Long) As Boolean
  HostIsMemoryError = ((ErrorCode = 8) Or (ErrorCode = 14) Or (ErrorCode = 1455))
End Function

'Tells whether an error code HostRunProgram gave means that the system lets no more processes be started (as Linux'
'EAGAIN): CreateProcessW's ERROR_NOT_ENOUGH_QUOTA (1816), measured 2026-12-22 on Windows 11 with the compiler in a Job
'Object that lets it have one process (JOB_OBJECT_LIMIT_ACTIVE_PROCESS). A job's limit on memory, for each process or
'for the whole job, gives 1455 there instead (HostIsMemoryError). Sixth fix round of 0.0.296: until then this was never
'True on Windows, and the process limit gave "Internal error in UBE".
Public Function HostIsProcessLimitError(ByVal ErrorCode As Long) As Boolean
  HostIsProcessLimitError = (ErrorCode = 1816)
End Function

'Tells whether an error code HostRunProgram gave means that the system cannot start the program for a reason of the
'tool or the machine: ERROR_FILE_NOT_FOUND (2), ERROR_PATH_NOT_FOUND (3), ERROR_ACCESS_DENIED (5), ERROR_BAD_EXE_FORMAT
'(193) and ERROR_EXE_MACHINE_TYPE_MISMATCH (216, a file that is no program: measured on Windows 11). RunTool then says
'that the tool could not be started, with exit code 2; any other start error is a fault in UBE (an invalid parameter,
'87, from a path the compiler made) and stays an internal error. Fix round 7 of 0.0.298: an explicit list, as round 6
'made every start error exit code 2.
Public Function HostIsStartError(ByVal ErrorCode As Long) As Boolean
  HostIsStartError = ((ErrorCode = 2) Or (ErrorCode = 3) Or (ErrorCode = 5) Or (ErrorCode = 193) Or (ErrorCode = 216))
End Function

'Tells whether a tool that ended with ExitCode was ended by the system because it got no more memory:
'STATUS_COMMITMENT_LIMIT (0xC000012D), which Windows gives a program whose commit fails as it starts (clang, lld-link
'and llvm-dlltool --version in a job of 3 or 4 MB, measured 2026-12-23). RunTool then gives the memory message, with
'exit code 2 (fix round 7 of 0.0.298: it was an internal error). 0xC00000FD, 0xC0000409 and 0xC0000005, which the same
'measurement gave at other limits, can be real faults of a tool and stay internal errors.
Public Function HostToolOutOfMemory(ByVal ExitCode As Long) As Boolean
  HostToolOutOfMemory = (ExitCode = STATUS_COMMITMENT_LIMIT)
End Function

'Tells whether a tool that ended with ExitCode and Output could not be started because the system could not load it:
'Windows' loader ends a program with a status of its own when a DLL it needs is not found (STATUS_DLL_NOT_FOUND,
'0xC0000135) or fails to start (STATUS_DLL_INIT_FAILED, 0xC0000142). A file that is no program at all is an error of
'CreateProcessW instead (HostRunProgram). RunTool then says the tool could not be started (HostToolNotLoadedText), with
'exit code 2. Fix round 6 of 0.0.298: until then False here, and the compile said "failed with exit code -1073741515".
Public Function HostToolNotLoaded(ByVal ExitCode As Long, Output As String) As Boolean
  HostToolNotLoaded = ((ExitCode = STATUS_DLL_NOT_FOUND) Or (ExitCode = STATUS_DLL_INIT_FAILED))
End Function

'Returns why the system could not load a tool HostToolNotLoaded named, in plain words with the status's number; "" when
'the text gets no memory. 0xC0000142 names both of its causes and claims neither: Windows gives it for a DLL whose start
'fails and from lack of memory alone (lld-link --version in a job of 3 MB, measured 2026-12-23; fix round 7 of 0.0.298:
'the text blamed a DLL).
Public Function HostToolNotLoadedText(ByVal ExitCode As Long, Output As String) As String
  On Error GoTo Failed
  If (ExitCode = STATUS_DLL_NOT_FOUND) Then
    HostToolNotLoadedText = "a DLL it needs was not found (status 0xC0000135)."
  ElseIf (ExitCode = STATUS_DLL_INIT_FAILED) Then
    HostToolNotLoadedText = "a DLL it needs failed to start (status 0xC0000142: a damaged DLL, or too little memory)."
  End If
  Exit Function

Failed:
  HostToolNotLoadedText = ""
End Function

'Returns the path of the library's project file (std-lib\UBECore.vbp): in the compiler's own folder or one
'folder up (the repository's layout). Returns "" when there is none, with the paths it tried, each in quotes,
'in Looked.
Public Function HostFindLibrary(ByRef Looked As String) As String
  Dim Folder As String
  Dim Length As Long

  On Error GoTo Failed
  Looked = ""
  Folder = String$(PATH_BUFFER, 0)
  Length = GetModuleFileNameW(0, StrPtr(Folder), PATH_BUFFER)
  If ((Length > 0) And (Length < PATH_BUFFER)) Then Folder = ParentFolder(Left$(Folder, Length)) Else Folder = ""
  If (Len(Folder) = 0) Then
    Looked = "(the compiler's folder cannot be found)"
    Exit Function
  End If
  If TryLibrary(Folder, Looked) Then
    HostFindLibrary = Folder & LIBRARY_PROJECT
    Exit Function
  End If
  Folder = ParentFolder(Left$(Folder, (Len(Folder) - 1)))
  If (Len(Folder) > 0) Then
    If TryLibrary(Folder, Looked) Then HostFindLibrary = Folder & LIBRARY_PROJECT
  End If
  Exit Function

Failed:
  Err.Raise Err.Number, HOST_FAULT_SOURCE, "find the library"
End Function

'Returns the path of the project of the library's part for a system (Folder and ProjectFile, such as win-lib
'and UBEWin.vbp), from the path of the library's project file (HostFindLibrary). Whether it is there is checked
'by reading it.
Public Function HostPlatformLibrary(ByVal LibraryPath As String, ByVal Folder As String, ByVal ProjectFile As String) As String
  HostPlatformLibrary = ParentFolder(LibraryPath) & Folder & "\" & ProjectFile
End Function

'Returns a path a project file names as this system reads it: on Windows as it is (\ and / both work).
Public Function HostProjectPath(ByVal Path As String) As String
  HostProjectPath = Path
End Function

'Returns the name of the system the compiler runs on: a program is made for it unless the command line names
'another (modBuild's TargetOfName).
Public Function HostDefaultTarget() As String
  HostDefaultTarget = "windows"
End Function

'Returns LLVM's bin folder with \ at the end. A 32-bit program finds the 64-bit Program Files in ProgramW6432.
Public Function HostLlvmFolder() As String
  Dim Base As String

  Base = HostEnvironment("ProgramW6432")
  If (Len(Base) = 0) Then Base = HostEnvironment("ProgramFiles")
  HostLlvmFolder = Base & "\LLVM\bin\"
End Function

'Says where HostLlvmFolder looks, for the message when LLVM is not there: the one folder it gives.
Public Function HostLlvmSearched() As String
  HostLlvmSearched = """" & HostLlvmFolder() & """"
End Function

'Returns the path of one of LLVM's tools (its name, such as clang) in a folder: on Windows it ends in .exe.
Public Function HostToolPath(ByVal Folder As String, ByVal Tool As String) As String
  HostToolPath = Folder & Tool & ".exe"
End Function

'Tells whether a folder (with \ at the end) holds the library's project file; adds the path to Looked.
Private Function TryLibrary(ByVal Folder As String, ByRef Looked As String) As Boolean
  If (Len(Looked) > 0) Then Looked = Looked & ", "
  Looked = Looked & """" & Folder & LIBRARY_PROJECT & """"
  TryLibrary = (HostPathKind(Folder & LIBRARY_PROJECT) = PATH_FILE)
End Function

'Returns the folder a path is in, with \ at the end ("" when the path has no folder).
Private Function ParentFolder(ByVal Path As String) As String
  Dim Index As Long

  For Index = Len(Path) To 1 Step -1
    If (Mid$(Path, Index, 1) = "\") Then
      ParentFolder = Left$(Path, Index)
      Exit Function
    End If
  Next Index
End Function

'Tells whether the compiler runs in the VB6 IDE: the 64-bit compiler never does.
Public Function HostRunsInIDE() As Boolean
  HostRunsInIDE = False
End Function

'Ends the process with an exit code.
Public Sub HostExit(ByVal ExitCode As Long)
  ExitProcess ExitCode
End Sub

'Ends the compile after a run-time error that went up to Sub Main, once its message is written: the one cleanup of such
'an end. Ends the host's running child (EndRunningChild), removes this compile's temporary folder with its files
'(CompileTempFolder), gives HostRetryCompile its turn (the Linux host may start the compile once more; this one does
'nothing) and ends the process with ExitCode. It runs after every routine the compile was in has ended and given back its
'memory; a step that fails all the same is skipped and the next one runs (On Error Resume Next), so the process always
'ends here with ExitCode. Until 0.0.300 a host routine's handler started this from deep inside (EndForFault), with all
'the compile's memory still held, and a fault in it then ended the process at once, leaving the temporary folder.
Public Sub HostEndAfterFault(ByVal ExitCode As Long)
  On Error Resume Next
  EndRunningChild
  If (Len(CompileTempFolder) > 0) Then RemoveLeftFolder CompileTempFolder
  CompileTempFolder = ""
  HostRetryCompile ExitCode
  HostExit ExitCode
End Sub
