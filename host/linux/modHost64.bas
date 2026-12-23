Attribute VB_Name = "modHost"
'The Linux host of the 64-bit compiler, which UBE builds from bootstrap\UBELinux.ube: the only module that talks
'to the operating system (command line, standard output and error, files, running LLVM, exit). It has the same
'public procedures as host\windows\modHost64.bas and talks to the system's C library (libc.so.6) through
'Declare. Linux's paths and texts are UTF-8: a String goes to libc as UTF-8 bytes ending in a 0 (CText), and
'what libc gives back is read as UTF-8 (TextOfC). The error codes it returns are errno's; HostErrorText gives
'their text (strerror).
Option Explicit

Public Const PATH_MISSING As Long = 0
Public Const PATH_FILE As Long = 1
Public Const PATH_FOLDER As Long = 2

Private Declare Function LibcOpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function LibcClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function LibcRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function LibcWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function LibcSeek Lib "libc.so.6" Alias "lseek" (ByVal Fd As Long, ByVal Offset As LongLong, ByVal Whence As Long) As LongLong
Private Declare Function LibcAccess Lib "libc.so.6" Alias "access" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function LibcUnlink Lib "libc.so.6" Alias "unlink" (ByVal Path As LongPtr) As Long
Private Declare Function LibcRename Lib "libc.so.6" Alias "rename" (ByVal Source As LongPtr, ByVal Target As LongPtr) As Long
Private Declare Function LibcMkdir Lib "libc.so.6" Alias "mkdir" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function LibcRmdir Lib "libc.so.6" Alias "rmdir" (ByVal Path As LongPtr) As Long
Private Declare Function LibcOpenDir Lib "libc.so.6" Alias "opendir" (ByVal Path As LongPtr) As LongPtr
Private Declare Function LibcReadDir Lib "libc.so.6" Alias "readdir" (ByVal Folder As LongPtr) As LongPtr
Private Declare Function LibcCloseDir Lib "libc.so.6" Alias "closedir" (ByVal Folder As LongPtr) As Long
Private Declare Function LibcStrError Lib "libc.so.6" Alias "strerror" (ByVal Number As Long) As LongPtr
Private Declare Function LibcGetEnv Lib "libc.so.6" Alias "getenv" (ByVal Name As LongPtr) As LongPtr
Private Declare Function LibcGetPid Lib "libc.so.6" Alias "getpid" () As Long
Private Declare Function LibcKill Lib "libc.so.6" Alias "kill" (ByVal Process As Long, ByVal Signal As Long) As Long
Private Declare Function LibcClockGetTime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, ByVal Place As LongPtr) As Long
Private Declare Function LibcReadLink Lib "libc.so.6" Alias "readlink" (ByVal Path As LongPtr, ByVal Buffer As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Function LibcPipe2 Lib "libc.so.6" Alias "pipe2" (ByVal Ends As LongPtr, ByVal Flags As Long) As Long
Private Declare Function LibcSpawn Lib "libc.so.6" Alias "posix_spawn" (ByVal Process As LongPtr, ByVal Path As LongPtr, ByVal Actions As LongPtr, ByVal Attributes As LongPtr, ByVal Arguments As LongPtr, ByVal Environment As LongPtr) As Long
Private Declare Function LibcActionsInit Lib "libc.so.6" Alias "posix_spawn_file_actions_init" (ByVal Actions As LongPtr) As Long
Private Declare Function LibcActionsDestroy Lib "libc.so.6" Alias "posix_spawn_file_actions_destroy" (ByVal Actions As LongPtr) As Long
Private Declare Function LibcActionsDup2 Lib "libc.so.6" Alias "posix_spawn_file_actions_adddup2" (ByVal Actions As LongPtr, ByVal Fd As Long, ByVal NewFd As Long) As Long
Private Declare Function LibcActionsOpen Lib "libc.so.6" Alias "posix_spawn_file_actions_addopen" (ByVal Actions As LongPtr, ByVal Fd As Long, ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function LibcActionsChdir Lib "libc.so.6" Alias "posix_spawn_file_actions_addchdir_np" (ByVal Actions As LongPtr, ByVal Path As LongPtr) As Long
Private Declare Function LibcWaitPid Lib "libc.so.6" Alias "waitpid" (ByVal Process As Long, ByRef Status As Long, ByVal Options As Long) As Long
Private Declare Function LibcDlSym Lib "libc.so.6" Alias "dlsym" (ByVal Library As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Sub LibcExit Lib "libc.so.6" Alias "exit" (ByVal Code As Long)
Private Declare Function LibcMemMove Lib "libc.so.6" Alias "memmove" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr) As LongPtr
Private Declare Function LibcGetCwd Lib "libc.so.6" Alias "getcwd" (ByVal Buffer As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Function LibcGetRLimit Lib "libc.so.6" Alias "getrlimit" (ByVal Resource As Long, ByVal Limits As LongPtr) As Long
Private Declare Function LibcSetRLimit Lib "libc.so.6" Alias "setrlimit" (ByVal Resource As Long, ByVal Limits As LongPtr) As Long
Private Declare Function LibcSetEnv Lib "libc.so.6" Alias "setenv" (ByVal Name As LongPtr, ByVal Value As LongPtr, ByVal Overwrite As Long) As Long
Private Declare Function LibcUnsetEnv Lib "libc.so.6" Alias "unsetenv" (ByVal Name As LongPtr) As Long
Private Declare Function LibcExecV Lib "libc.so.6" Alias "execv" (ByVal Path As LongPtr, ByVal Arguments As LongPtr) As Long
'The folders bash and dash search for a program when PATH is not set (seen on Linux Mint 22.2, 2026-12-21).
Private Const SHELL_PATH As String = "/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin"

'The library's project file (the list of its portable modules), from a folder the compiler looks in.
Private Const LIBRARY_PROJECT As String = "std-lib/UBECore.vbp"

'open's flags on x86-64 Linux, and the mode of a new file (rw for all, less the umask) or program (rwx).
Private Const OPEN_READ As Long = 0
Private Const OPEN_WRITE As Long = 1
Private Const OPEN_CREATE As Long = &H40&
Private Const OPEN_APPEND As Long = &H400&
Private Const OPEN_TRUNCATE As Long = &H200&
Private Const OPEN_DIRECTORY As Long = &H10000
Private Const OPEN_NO_INHERIT As Long = &H80000
Private Const OPEN_PATH_ONLY As Long = &H200000
Private Const FILE_MODE As Long = 438     'octal 666
Private Const PROGRAM_MODE As Long = 511  'octal 777
Private Const FOLDER_MODE As Long = 448   'octal 700
'access: the right to run a file (X_OK), to write one (W_OK).
Private Const ACCESS_RUN As Long = 1
Private Const ACCESS_WRITE As Long = 2

'errno values.
Private Const ERRNO_EINTR As Long = 4
Private Const ERRNO_EPERM As Long = 1
Private Const ERRNO_EXDEV As Long = 18
Private Const ERRNO_EISDIR As Long = 21
Private Const ERRNO_EFBIG As Long = 27
Private Const ERRNO_ETXTBSY As Long = 26
Private Const ERRNO_EINVAL As Long = 22
Private Const ERRNO_ENOSYS As Long = 38
'Start errors of the tool or the machine (HostIsStartError).
Private Const ERRNO_ENOENT As Long = 2
Private Const ERRNO_EACCES As Long = 13
Private Const ERRNO_ENOEXEC As Long = 8
'Without memory (posix_spawn, fork): RunTool says so (HostIsMemoryError).
Private Const ERRNO_ENOMEM As Long = 12
'No more processes allowed (fork, clone: the user's RLIMIT_NPROC, the system's threads-max or pid_max, a cgroup's
'pids.max): RunTool says so (HostIsProcessLimitError).
Private Const ERRNO_EAGAIN As Long = 11
'The signal that ends a process at once (kill).
Private Const SIGNAL_KILL As Long = 9

Private Const READ_CHUNK As Long = 65536

'RLIMIT_DATA (getrlimit, setrlimit: a struct of two 64-bit numbers, the soft limit and the hard limit): the most
'private, writable memory a process may have (malloc's blocks, its heap, anonymous mappings), counted when it is taken,
'not when it is first used. Its stack, address space reserved without access and files mapped to be read are not
'counted, unlike RLIMIT_AS (ulimit -v), which the compiler leaves alone. RLIM_INFINITY (-1): no limit.
Private Const RLIMIT_DATA As Long = 2
'RLIMIT_AS (ulimit -v): all the address space a process may have. Only read (HostRetryCompile).
Private Const RLIMIT_AS As Long = 9
Private Const LIMIT_NONE As LongLong = -1
'The part of the machine's memory (MemTotal) BoundMemory leaves to the system and the other programs: 1/RESERVE_PART.
Private Const RESERVE_PART As Long = 32
'The environment variable that marks the compiler started once more by HostRetryCompile, so it is started again only once.
Private Const RETRY_MARK As String = "UBE_MEMORY_RETRY"
'One compile per process, and the LLVM tools are started one after another (0.0.297). The data limit is the whole
'process's, and the variables below are the module's, not a thread's: if two threads started tools, one thread's bound
'(BoundMemory) could fall between another's RestoreMemoryLimit and its posix_spawn, and that tool would run under the
'bound. A compiler that runs compiles or tools on several threads must hold one lock around RestoreMemoryLimit, the
'spawn and BoundMemory (HostRunProgram), and keep BoundFree, BoundHeld and OutOfMemoryNoted per compile.
'The data limit the compiler was started with (the user's: its soft and hard limit), read once by BoundMemory. The
'compiler's own bound never goes above it, and the LLVM tools are started with it (HostRunProgram).
Private UserLimitRead As Boolean
Private UserDataLimit As LongLong
Private UserDataHardLimit As LongLong
'The bound in force (bytes, set when BoundSet) and, from when it was taken, the memory the machine had free (kilobytes:
'MemAvailable and SwapFree) and the compiler's own memory (kilobytes in memory or swap: RssAnon and VmSwap), for
'HostRetryCompile.
Private BoundSet As Boolean
Private BoundBytes As LongLong
Private BoundFree As LongLong
Private BoundHeld As LongLong
'This process is the compiler started once more (RETRY_MARK), read once by HostNewCompile.
Private RetryMarkRead As Boolean
Private IsRetry As Boolean
'The compile ran out of memory (HostNoteOutOfMemory): the messages are kept in HeldErrors until HostRetryCompile has
'decided whether the compile is started once more.
Private OutOfMemoryNoted As Boolean
Private HeldErrors As String
'MEMORY_LINE is kept with them (HostWriteMemoryLine).
Private MemoryLineHeld As Boolean
'The exit code a routine of the host is ending the compile with after a run-time error (EndForFault), else 0.
Private EndingExitCode As Long
'How deep the host is in ending the compile after a fault (HostEndAfterFault, EndForFault): 0 while it is not; 1 while
'it ends it; a fault then writes the messages kept so far and ends the process at once with EndingExitCode, and one more
'ends it without a word, so nothing can start the end again.
Private EndingDepth As Long
'This compile's temporary folder (HostNewTempFolder, without its / at the end), "" when there is none or it was removed:
'HostEndAfterFault removes it with its files when a fault ends the compile.
Private CompileTempFolder As String
'The host's running child: the process number of the program HostRunProgram started and has not waited for yet, else 0.
'The one place every end of the compile finds it (EndRunningChild). One compile per process, tools one after another
'(see UserLimitRead); a compiler that runs tools on several threads keeps one per thread.
Private RunningChild As Long
'While FaultsReturn is above 0, a fault in a helper does not end the compile: EndForFault and EndWithMemoryLine only set
'FaultReturned and return, the helper gives its failure (False, "", an error code) and the caller goes on without what
'it asked for. Used where a helper's failure must not end the compile (BoundMemory's /proc reads: the bound only helps),
'and where the compile is being ended already (HostRetryCompile: one message, not two). Fix round 5 of 0.0.298.
Private FaultsReturn As Long
Private FaultReturned As Boolean
'The line WriteLine writes when the message itself cannot be made for lack of memory, as bytes made at the start
'(MakeFixedLine, from HostStart), so that writing it needs no memory: a fixed-size array of the module, which
'lives with the module's variables.
Private Const MEMORY_LINE As String = "Error: There is not memory enough to write a message: the compiler ran out of memory."
Private FixedLine(0 To 127) As Byte
Private FixedLineLength As Long
'RLIMIT_STACK (ulimit -s), and the name under which every UBE program keeps the stack limit it was started with
'(modTargetLinux, LinuxStartupIR): its start raises the limit to 64 MB, and the programs it starts would get that.
Private Const RLIMIT_STACK As Long = 3
Private Const USER_STACK_NAME As String = "ube_user_stack_limit"
'struct dirent (readdir, x86-64): d_type at 18 (4 a folder), d_name from 19.
Private Const DIRENT_TYPE As Long = 18
Private Const DIRENT_NAME As Long = 19
Private Const DIRENT_FOLDER As Long = 4
'posix_spawn_file_actions_t is 80 bytes in glibc; room for more.
Private Const ACTIONS_BYTES As Long = 256

'Called first in Sub Main, before anything can fail: makes the line written when a message gets no memory (MakeFixedLine).
'Until fix round 4 of 0.0.298 HostGetArguments made it, after LoadUnicodeTables: an error 7 before it ended with no word.
Public Sub HostStart()
  MakeFixedLine
End Sub

'Fills Arguments (from 0) with the command-line arguments after the program's name; returns their number. Read
'from /proc/self/cmdline: each argument in UTF-8, ending in a 0.
Public Function HostGetArguments(Arguments() As String) As Long
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Start As Long
  Dim Index As Long
  Dim Found As Long

  On Error GoTo Failed
  If (HostReadFile("/proc/self/cmdline", Bytes, Count) <> 0) Then Exit Function
  'The first is the program's own name.
  For Index = 0 To (Count - 1)
    If (Bytes(Index) = 0) Then Found = (Found + 1)
  Next Index
  If (Found < 2) Then Exit Function
  ReDim Arguments(0 To (Found - 2)) As String
  Found = 0
  Start = 0
  For Index = 0 To (Count - 1)
    If (Bytes(Index) = 0) Then
      If (Found > 0) Then Arguments(Found - 1) = TextOfUtf8(Bytes, Start, (Index - Start))
      Found = (Found + 1)
      Start = (Index + 1)
    End If
  Next Index
  HostGetArguments = (Found - 1)
  Exit Function

Failed:
  EndForFault Err.Number, "read the command line"
  EndWithMemoryLine
End Function

'Writes one line to standard output.
Public Sub HostWriteOutput(ByVal Text As String)
  WriteLine 1, Text
End Sub

'Writes one line to standard error, where all messages go. After the compile ran out of memory (HostNoteOutOfMemory)
'the line is kept until HostRetryCompile or HostExit writes it, or drops it when the compile is started once more. Text is
'ByRef, so that the call needs no copy of it (and no memory); WriteLine and WriteText take theirs so too.
Public Sub HostWriteError(Text As String)
  If OutOfMemoryNoted Then
    On Error GoTo NoRoom
    HeldErrors = (HeldErrors & Text & vbLf)
    Exit Sub
  End If
  WriteLine 2, Text
  Exit Sub

NoRoom:
  'No memory to keep the line (error 7): what is kept and the line are written now.
  Resume WriteNow
WriteNow:
  WriteHeldErrors
  WriteLine 2, Text
End Sub

'Writes the lines HostWriteError kept, and keeps no more.
Private Sub WriteHeldErrors()
  OutOfMemoryNoted = False
  'As they are: each ends in its LF already (no copy without the last one, which could need memory there is not).
  If (Len(HeldErrors) > 0) Then WriteText 2, HeldErrors
  HeldErrors = ""
  If MemoryLineHeld Then WriteFixedLine 2
  MemoryLineHeld = False
End Sub

'Writes MEMORY_LINE to standard error: Sub Main's handler, when it has no memory even to make its message. While the
'messages are kept (HostWriteError) it is kept too, after them, so a compile started once more does not show it.
Public Sub HostWriteMemoryLine()
  If OutOfMemoryNoted Then
    MemoryLineHeld = True
  Else
    WriteFixedLine 2
  End If
End Sub

'Writes text and a line end (LF) as UTF-8 to a descriptor; what it does not take is dropped. When the line gets no
'memory it writes MEMORY_LINE instead (WriteText).
Private Sub WriteLine(ByVal Fd As Long, Text As String)
  Dim Line As String

  On Error GoTo NoMemory
  Line = Text & vbLf
  If (Len(Line) = (Len(Text) + 1)) Then
    WriteText Fd, Line
  Else
    'The statement above was skipped (no memory for the line).
    WriteFixedLine Fd
  End If
  Exit Sub

NoMemory:
  WriteFixedLine Fd
End Sub

'Writes text as UTF-8 to a descriptor. When its bytes get no memory it writes MEMORY_LINE instead (FixedLine, which
'needs none), so a message is never dropped without a word (0.0.298: the exit code came with no message).
Private Sub WriteText(ByVal Fd As Long, Text As String)
  Dim Bytes() As Byte
  Dim Count As Long

  On Error GoTo NoMemory
  'Minus a run-time error's number when the bytes could not be made (EncodeUtf8), also when this statement was skipped.
  Count = -7
  Count = EncodeUtf8(Text, Bytes)
  If (Count < 0) Then
    WriteFixedLine Fd
  ElseIf (Count > 0) Then
    Call WriteAll(Fd, Bytes, Count)
  End If
  Exit Sub

NoMemory:
  WriteFixedLine Fd
End Sub

'Writes MEMORY_LINE (FixedLine, made at the start) to a descriptor: no memory is needed for it.
Private Sub WriteFixedLine(ByVal Fd As Long)
  If (FixedLineLength > 0) Then Call LibcWrite(Fd, VarPtr(FixedLine(0)), FixedLineLength)
End Sub

'Makes FixedLine: MEMORY_LINE and LF, as ASCII bytes (called at the start, from HostStart). Without memory for
'it FixedLineLength stays 0 and WriteFixedLine writes nothing.
Private Sub MakeFixedLine()
  Dim Index As Long
  Dim Length As Long

  On Error GoTo NoMemory
  Length = Len(MEMORY_LINE)
  For Index = 1 To Length
    FixedLine(Index - 1) = CByte(AscW(Mid$(MEMORY_LINE, Index, 1)))
  Next Index
  FixedLine(Length) = 10
  FixedLineLength = (Length + 1)
  Exit Sub

NoMemory:
  FixedLineLength = 0
End Sub

'Writes Count bytes to a descriptor, again after a signal broke in; returns 0 or errno.
Private Function WriteAll(ByVal Fd As Long, Bytes() As Byte, ByVal Count As Long) As Long
  Dim Done As Long
  Dim Written As LongPtr

  On Error GoTo Failed
  Do While (Done < Count)
    Written = LibcWrite(Fd, VarPtr(Bytes(Done)), (Count - Done))
    If (Written < 0) Then
      If (Err.LastDllError <> ERRNO_EINTR) Then
        WriteAll = Err.LastDllError
        Exit Function
      End If
    ElseIf (Written = 0) Then
      WriteAll = ERRNO_EFBIG
      Exit Function
    Else
      Done = (Done + Written)
    End If
  Loop
  Exit Function

Failed:
  EndForFault Err.Number, "write a file"
  EndWithMemoryLine
End Function

'Tells whether a path is missing, a file or a folder (a folder opens with O_DIRECTORY; O_PATH needs no right to
'read it).
Public Function HostPathKind(ByVal Path As String) As Long
  Dim CPath() As Byte
  Dim Fd As Long

  If Not CText(Path, CPath) Then Exit Function
  Fd = LibcOpen(VarPtr(CPath(0)), (OPEN_PATH_ONLY Or OPEN_DIRECTORY Or OPEN_NO_INHERIT), 0)
  If (Fd >= 0) Then
    Call LibcClose(Fd)
    HostPathKind = PATH_FOLDER
  ElseIf (LibcAccess(VarPtr(CPath(0)), 0) = 0) Then
    HostPathKind = PATH_FILE
  Else
    HostPathKind = PATH_MISSING
  End If
End Function

'Opens a file for reading to see that it can be read; sets FileIsEmpty. Returns 0 or errno (EISDIR for a
'folder, which Linux would open).
Public Function HostCheckReadable(ByVal Path As String, ByRef FileIsEmpty As Boolean) As Long
  Dim CPath() As Byte
  Dim Fd As Long
  Dim Size As LongLong

  If (HostPathKind(Path) = PATH_FOLDER) Then
    HostCheckReadable = ERRNO_EISDIR
    Exit Function
  End If
  If Not CText(Path, CPath) Then
    HostCheckReadable = ERRNO_EPERM
    Exit Function
  End If
  Fd = LibcOpen(VarPtr(CPath(0)), (OPEN_READ Or OPEN_NO_INHERIT), 0)
  If (Fd < 0) Then
    HostCheckReadable = Err.LastDllError
    Exit Function
  End If
  Size = LibcSeek(Fd, 0, 2)
  Call LibcClose(Fd)
  FileIsEmpty = (Size = 0)
End Function

'Opens a file for writing to see that it can be written, without changing it; a file that did not exist
'before is removed again. A program that is still running cannot be opened for writing (ETXTBSY), but the compiler
'replaces the output by renaming the new program onto it (HostMoveFile), which Linux allows: then only the folder must
'be writable (until the fourth fix round of 0.0.296, compiling again while the program ran failed with "Text file
'busy"). Returns 0 or errno.
Public Function HostCheckWritable(ByVal Path As String) As Long
  Dim CPath() As Byte
  Dim CFolder() As Byte
  Dim Fd As Long
  Dim Existed As Boolean
  Dim Position As Long
  Dim Folder As String

  If Not CText(Path, CPath) Then
    HostCheckWritable = ERRNO_EPERM
    Exit Function
  End If
  Existed = (LibcAccess(VarPtr(CPath(0)), 0) = 0)
  Fd = LibcOpen(VarPtr(CPath(0)), (OPEN_WRITE Or OPEN_CREATE Or OPEN_NO_INHERIT), FILE_MODE)
  If (Fd < 0) Then
    HostCheckWritable = Err.LastDllError
    If (HostCheckWritable = ERRNO_ETXTBSY) Then
      'The folder: the path up to its last /, or "." for a name alone.
      Folder = "."
      For Position = Len(Path) To 1 Step -1
        If (Mid$(Path, Position, 1) = "/") Then
          Folder = Left$(Path, Position)
          Exit For
        End If
      Next Position
      If CText(Folder, CFolder) Then
        If (LibcAccess(VarPtr(CFolder(0)), (ACCESS_WRITE Or ACCESS_RUN)) = 0) Then
          HostCheckWritable = 0
        Else
          HostCheckWritable = Err.LastDllError
        End If
      End If
    End If
    Exit Function
  End If
  Call LibcClose(Fd)
  If Not Existed Then Call LibcUnlink(VarPtr(CPath(0)))
End Function

'Returns the system's text for an error code (strerror), or the code itself when there is none.
Public Function HostErrorText(ByVal ErrorCode As Long) As String
  Dim Text As String

  Text = TextOfC(LibcStrError(ErrorCode))
  If (Len(Text) = 0) Then Text = "system error " & CStr(ErrorCode) Else Text = Text & " (" & CStr(ErrorCode) & ")"
  HostErrorText = Text & "."
End Function

'Returns the text for the error code of a file the compiler writes, moves or checks: on Linux, where another program
'reading a file never stops the compiler from writing, moving or deleting it, the system's text (HostErrorText). The
'Windows host also says there how long it waited for a file another program held.
Public Function HostFileErrorText(ByVal ErrorCode As Long) As String
  HostFileErrorText = HostErrorText(ErrorCode)
End Function

'Starts a compile. The Windows host starts its waits for files other programs hold afresh here; the Linux host never
'waits for such a file, so it keeps nothing for that. It notes whether it is the compiler started once more after it
'ran out of memory (RETRY_MARK, HostRetryCompile; the mark is taken out of the environment, so the LLVM tools do not
'get it), and bounds the compiler's memory to what the machine has free (BoundMemory).
Public Sub HostNewCompile()
  Dim CName() As Byte

  If Not RetryMarkRead Then
    RetryMarkRead = True
    If CText(RETRY_MARK, CName) Then
      If (LibcGetEnv(VarPtr(CName(0))) <> 0) Then
        IsRetry = True
        Call LibcUnsetEnv(VarPtr(CName(0)))
      End If
    End If
  End If
  BoundMemory
End Sub

'Bounds the compiler's memory to what the machine has free now (0.0.297), so that a program that needs more memory than
'the machine has gets the compiler's message ("There is not memory enough ...") instead of the kernel's OOM killer:
'Linux overcommits, so without a bound every allocation succeeds until its pages are used, and then the kernel ends the
'largest process with no word (measured on Mint, 5.9 GB and 2 GB of swap: 76 s, the last 55 of them with the machine
'standing still). The bound is the soft RLIMIT_DATA: the data the compiler has now (VmData) and the room MemoryRoom
'gives: the memory the machine has free, in memory and in swap (MemAvailable and SwapFree), less a reserve for the
'system and the other programs. Swap counts as Windows counts its page file in its commit limit: a compile that can
'finish by swapping finishes; one that needs more gets the message once the swap is used too. The bound is never above
'the limit the compiler was started with (the user's ulimit -d), whose hard limit it keeps. Taken at each compile's
'start and again after each LLVM tool is started (HostRunProgram). When anything fails, no bound is taken and the
'compile goes on without it (the bound only helps, the compile does not depend on it): at a compile's start the limit
'stays the one the compiler was started with; after a tool was started, RestoreMemoryLimit has already given that limit
'back, so the compile then has no bound at all, and BoundSet is False (RestoreMemoryLimit cleared it), so a compile
'that then runs out of memory is not started once more (HostRetryCompile): it did not run into a bound of its own.
Private Sub BoundMemory()
  Dim Limits(0 To 1) As LongLong
  Dim Available As LongLong
  Dim SwapFree As LongLong
  Dim Total As LongLong
  Dim Data As LongLong
  Dim Held As LongLong
  Dim Bound As LongLong

  On Error GoTo Failed
  If Not UserLimitRead Then
    If (LibcGetRLimit(RLIMIT_DATA, VarPtr(Limits(0))) <> 0) Then Exit Sub
    UserDataLimit = Limits(0)
    UserDataHardLimit = Limits(1)
    UserLimitRead = True
  End If
  If Not ReadMemory(Available, SwapFree, Total, Data, Held) Then Exit Sub
  'A number below 0 is unknown (ReadMemory presets -1): no bound (fix round 6 of 0.0.298: a skipped read left 0, taken as
  'a real number, and the bound came out too small).
  If ((Available < 0) Or (SwapFree < 0) Or (Total < 0) Or (Data < 0) Or (Held < 0)) Then Exit Sub
  Bound = ((Data + MemoryRoom((Available + SwapFree), Total)) * 1024)
  If ((UserDataLimit <> LIMIT_NONE) And (UserDataLimit < Bound)) Then Bound = UserDataLimit
  Limits(0) = Bound
  Limits(1) = UserDataHardLimit
  If (LibcSetRLimit(RLIMIT_DATA, VarPtr(Limits(0))) <> 0) Then Exit Sub
  BoundBytes = Bound
  BoundFree = (Available + SwapFree)
  BoundHeld = Held
  BoundSet = True
  Exit Sub

Failed:
  'No memory to read the files (error 7), or a number too large for its type (error 6, in a damaged /proc): the limit
  'stays as it was.
End Sub

'Returns the memory (kilobytes) a compile may take beyond what it has, from the memory the machine has free in memory
'and swap (Free) and all its memory (Total): Free less 1/RESERVE_PART of Total, left for the system and the other
'programs, but never less than half of Free. So whenever Free is less than twice the reserve, the room is half of Free,
'and a machine that has less than the reserve free still compiles what fits in half of it ("hello" takes about 27 MB).
Private Function MemoryRoom(ByVal Free As LongLong, ByVal Total As LongLong) As LongLong
  Dim Room As LongLong

  Room = (Free - (Total \ RESERVE_PART))
  If (Room < (Free \ 2)) Then Room = (Free \ 2)
  If (Room < 0) Then Room = 0
  MemoryRoom = Room
End Function

'Reads the machine's memory from /proc/meminfo (Available: MemAvailable, SwapFree, Total: MemTotal) and the
'compiler's own from /proc/self/status (Data: VmData; Held: RssAnon and VmSwap, its memory in use, in memory or
'swapped out), all in kilobytes. Returns False when a file or a line is missing (a machine without swap has SwapFree 0),
'and when a read fails for lack of memory or a fault: its helpers then return to it instead of ending the compile
'(FaultsReturn), so its callers go on without the numbers (fix round 5 of 0.0.298: a fault here ended the compile, from
'BoundMemory just after a tool was started, and from HostRetryCompile with a second message). Every number starts at -1,
'unknown, so that one a skipped statement did not set is never taken as 0 (fix round 6 of 0.0.298). FaultsReturn is set
'back to what it was however the read ends: a run-time error that reaches the handler (under VB6's error propagation,
'0.0.300, one that jumps past the line after the read) must not leave it raised, or every later fault of the host would
'return in silence instead of ending the compile (fix round 6).
Private Function ReadMemory(ByRef Available As LongLong, ByRef SwapFree As LongLong, ByRef Total As LongLong, ByRef Data As LongLong, ByRef Held As LongLong) As Boolean
  Dim Read As Boolean
  Dim Kept As Boolean
  Dim KeptCount As Long

  KeptCount = FaultsReturn
  Kept = FaultReturned
  On Error GoTo Failed
  Available = -1
  SwapFree = -1
  Total = -1
  Data = -1
  Held = -1
  FaultReturned = False
  FaultsReturn = (KeptCount + 1)
  Read = ReadMemoryFiles(Available, SwapFree, Total, Data, Held)
  FaultsReturn = KeptCount
  If FaultReturned Then Read = False
  FaultReturned = Kept
  ReadMemory = Read
  Exit Function

Failed:
  'The counter and the note first, then the failure goes to the caller (False: no numbers).
  FaultsReturn = KeptCount
  FaultReturned = Kept
  ReadMemory = False
End Function

'Reads the numbers for ReadMemory, while FaultsReturn is above 0: a helper that failed has set FaultReturned. Each
'number is -1 until it is read; a run-time error here (a String with no memory for its copy: error 7) sets FaultReturned
'too, so ReadMemory gives False (fix round 6 of 0.0.298: there was no handler, and a skipped statement left a number 0).
Private Function ReadMemoryFiles(ByRef Available As LongLong, ByRef SwapFree As LongLong, ByRef Total As LongLong, ByRef Data As LongLong, ByRef Held As LongLong) As Boolean
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Text As String
  Dim Resident As LongLong
  Dim Swapped As LongLong

  On Error GoTo Failed
  Available = -1
  SwapFree = -1
  Total = -1
  Data = -1
  Held = -1
  Resident = -1
  Swapped = -1
  If (HostReadFile("/proc/meminfo", Bytes, Count) <> 0) Then Exit Function
  If FaultReturned Then Exit Function
  Text = TextOfUtf8(Bytes, 0, Count)
  If FaultReturned Then Exit Function
  Available = ProcKilobytes(Text, "MemAvailable:")
  SwapFree = ProcKilobytes(Text, "SwapFree:")
  Total = ProcKilobytes(Text, "MemTotal:")
  Text = ""
  If (HostReadFile("/proc/self/status", Bytes, Count) <> 0) Then Exit Function
  If FaultReturned Then Exit Function
  Text = TextOfUtf8(Bytes, 0, Count)
  If FaultReturned Then Exit Function
  Data = ProcKilobytes(Text, "VmData:")
  Resident = ProcKilobytes(Text, "RssAnon:")
  Swapped = ProcKilobytes(Text, "VmSwap:")
  If ((Available < 0) Or (SwapFree < 0) Or (Total < 0) Or (Data < 0) Or (Resident < 0) Or (Swapped < 0)) Then Exit Function
  Held = (Resident + Swapped)
  ReadMemoryFiles = True
  Exit Function

Failed:
  FaultReturned = True
  ReadMemoryFiles = False
End Function

'Notes that the compile ran out of memory (CaughtErrorText, for every "There is not memory enough ...: the compiler
'ran out of memory."), so that its messages are kept until HostRetryCompile has decided. In the compiler started once
'more it notes nothing: it is not started again.
Public Sub HostNoteOutOfMemory()
  If Not IsRetry Then OutOfMemoryNoted = True
End Sub

'Called with the compile's exit code before the compiler ends (Sub Main). When the compile ran out of memory under the
'bound (HostNoteOutOfMemory) and the machine has more memory free now than when the bound was taken, the compiler is
'started once more, in this process (execv of /proc/self/exe with the same arguments and RETRY_MARK), and takes a bound
'from what is free then: this covers a compile that started while memory was briefly tight. "More" is more than the
'reserve (1/RESERVE_PART of the machine's memory), so that what comes and goes as other programs run starts no second
'compile, which would take as long as the first. The free memory now counts the compiler's own memory in use too, which
'a fresh start gives back. No second start when a limit the user set (ulimit -d, ulimit -v) may be what was reached:
'more free memory does not change it. Otherwise, and when the start fails, the kept messages are written. The compile is
'ending here, so its helpers' faults do not end it again (FaultsReturn): a failed read means no second start, and the
'one message kept is written (fix round 5 of 0.0.298: a failed /proc read added "not memory enough to read a file").
'FaultsReturn is set back to what it was however this ends: a run-time error that reaches the handler (under VB6's error
'propagation, 0.0.300, one that jumps past the line that sets it back) must not leave it raised (fix round 6); the
'handler then writes the kept messages, as the end here does.
Public Sub HostRetryCompile(ByVal ExitCode As Long)
  Dim KeptCount As Long
  Dim Writing As Boolean

  KeptCount = FaultsReturn
  On Error GoTo Failed
  If (OutOfMemoryNoted And (ExitCode <> 0)) Then
    FaultsReturn = (KeptCount + 1)
    FaultReturned = False
    If MoreMemoryFree() Then
      If Not FaultReturned Then StartAgain
    End If
    FaultsReturn = KeptCount
    FaultReturned = False
  End If
  Writing = True
  WriteHeldErrors
  Exit Sub

Failed:
  FaultsReturn = KeptCount
  FaultReturned = False
  'No second start; the kept messages are written once (not again when the fault came while they were written).
  If Not Writing Then WriteHeldErrors
End Sub

'Tells whether the memory free now would give a fresh compile a bound larger than the one in force by more than the
'reserve, and no limit the user set stands in the way (HostRetryCompile).
Private Function MoreMemoryFree() As Boolean
  Dim Limits(0 To 1) As LongLong
  Dim Available As LongLong
  Dim SwapFree As LongLong
  Dim Total As LongLong
  Dim Data As LongLong
  Dim Held As LongLong
  Dim Room As LongLong

  On Error GoTo Failed
  If Not BoundSet Then Exit Function
  If ((UserDataLimit <> LIMIT_NONE) And (UserDataLimit <= BoundBytes)) Then Exit Function
  If (LibcGetRLimit(RLIMIT_AS, VarPtr(Limits(0))) <> 0) Then Exit Function
  If (Limits(0) <> LIMIT_NONE) Then Exit Function
  If Not ReadMemory(Available, SwapFree, Total, Data, Held) Then Exit Function
  'A number below 0 is unknown (ReadMemory presets -1): no second start (fix round 6 of 0.0.298).
  If ((Available < 0) Or (SwapFree < 0) Or (Total < 0) Or (Data < 0) Or (Held < 0)) Then Exit Function
  Room = MemoryRoom(((Available + SwapFree) + (Held - BoundHeld)), Total)
  MoreMemoryFree = (Room > (MemoryRoom(BoundFree, Total) + (Total \ RESERVE_PART)))
  Exit Function

Failed:
  'No memory to read the files (error 7), or a number too large for its type (error 6): no second start.
  MoreMemoryFree = False
End Function

'Starts the compiler once more in this process (HostRetryCompile): the same program (/proc/self/exe) with the same
'arguments (/proc/self/cmdline), RETRY_MARK in its environment, and the data limit the compiler was started with
'(execv keeps the limits). Returns only when it could not: the mark is taken out again, the bound taken again.
Private Sub StartAgain()
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Index As Long
  Dim Found As Long
  Dim Places() As LongPtr
  Dim CPath() As Byte
  Dim CName() As Byte
  Dim CValue() As Byte
  Dim KeptStack As LongLong
  Dim StackGiven As Boolean

  On Error GoTo Failed
  If (HostReadFile("/proc/self/cmdline", Bytes, Count) <> 0) Then Exit Sub
  If (Count = 0) Then Exit Sub
  If (Bytes(Count - 1) <> 0) Then Exit Sub
  For Index = 0 To (Count - 1)
    If (Bytes(Index) = 0) Then Found = (Found + 1)
  Next Index
  'argv: the place of each argument in Bytes, then a null.
  ReDim Places(0 To Found) As LongPtr
  Places(0) = VarPtr(Bytes(0))
  Found = 1
  For Index = 0 To (Count - 2)
    If (Bytes(Index) = 0) Then
      Places(Found) = VarPtr(Bytes(Index + 1))
      Found = (Found + 1)
    End If
  Next Index
  If Not CText("/proc/self/exe", CPath) Then Exit Sub
  If Not CText(RETRY_MARK, CName) Then Exit Sub
  If Not CText("1", CValue) Then Exit Sub
  If (LibcSetEnv(VarPtr(CName(0)), VarPtr(CValue(0)), 1) <> 0) Then Exit Sub
  RestoreMemoryLimit
  StackGiven = GiveUserStackLimit(KeptStack)
  'A fault there returned (HostRetryCompile: FaultsReturn): no second start with the stack limit unknown.
  If FaultReturned Then Exit Sub
  Call LibcExecV(VarPtr(CPath(0)), VarPtr(Places(0)))
  If StackGiven Then KeepStackLimit KeptStack
  Call LibcUnsetEnv(VarPtr(CName(0)))
  BoundMemory
  Exit Sub

Failed:
  'No memory for the arguments (error 7): the compiler is not started again.
End Sub

'Gives the process the data limit back that the compiler was started with, just before an LLVM tool is started
'(HostRunProgram): a started program takes its limits from the compiler, and the bound is for the compiler alone (the
'memory the machine had free when it was taken, with the compiler's own data in it), so the tools run as they would
'without it. Once the limit is given back no bound is in force, so BoundSet is cleared until BoundMemory takes one again.
Private Sub RestoreMemoryLimit()
  Dim Limits(0 To 1) As LongLong

  If Not UserLimitRead Then Exit Sub
  Limits(0) = UserDataLimit
  Limits(1) = UserDataHardLimit
  If (LibcSetRLimit(RLIMIT_DATA, VarPtr(Limits(0))) = 0) Then BoundSet = False
End Sub

'Gives the process the stack limit (soft RLIMIT_STACK) it was started with, just before a program is started
'(HostRunProgram, StartAgain), and sets Kept to the limit in force until then; tells whether it changed it. Every UBE
'program's start raises the limit to 64 MB (modTargetLinux, LinuxStartupIR) and keeps the limit it was started with in
'ube_user_stack_limit (0 when it raised nothing), and a started program takes the limits of the one that starts it: until
'0.0.298 every LLVM tool ran with 64 MB, and ld.lld's threads each took a stack that size (std::system_error under ulimit
'-d and -v). As with the memory limit (RestoreMemoryLimit), the limit in force comes back at once (KeepStackLimit); while
'the lower limit is in force the compiler's own stack must not grow past it, which a start, near the top of the
'compiler's calls, does not need. A compiler built before 0.0.298 has no ube_user_stack_limit: nothing is changed then.
'A run-time error here (no memory for the name: error 7) ends the compile, as EndForFault says: the tool is never
'started with the 64 MB stack in silence (until fix round 4 of 0.0.298 the handler gave False, and the compile went on).
'While FaultsReturn is above 0 (StartAgain) it returns False with FaultReturned set, and StartAgain starts nothing.
Private Function GiveUserStackLimit(ByRef Kept As LongLong) As Boolean
  Dim Limits(0 To 1) As LongLong
  Dim CName() As Byte
  Dim Place As LongPtr
  Dim User As LongLong

  On Error GoTo Failed
  If Not CText(USER_STACK_NAME, CName) Then Exit Function
  Place = LibcDlSym(0, VarPtr(CName(0)))
  If (Place = 0) Then Exit Function
  User = PeekLongLong(Place)
  If (User = 0) Then Exit Function
  If (LibcGetRLimit(RLIMIT_STACK, VarPtr(Limits(0))) <> 0) Then Exit Function
  If (Limits(0) = User) Then Exit Function
  Kept = Limits(0)
  Limits(0) = User
  If (LibcSetRLimit(RLIMIT_STACK, VarPtr(Limits(0))) <> 0) Then Exit Function
  GiveUserStackLimit = True
  Exit Function

Failed:
  EndForFault Err.Number, "give a started program the stack limit"
  EndWithMemoryLine
End Function

'Sets the soft stack limit back to Kept, the one in force before GiveUserStackLimit gave the user's.
Private Sub KeepStackLimit(ByVal Kept As LongLong)
  Dim Limits(0 To 1) As LongLong

  If (LibcGetRLimit(RLIMIT_STACK, VarPtr(Limits(0))) <> 0) Then Exit Sub
  Limits(0) = Kept
  Call LibcSetRLimit(RLIMIT_STACK, VarPtr(Limits(0)))
End Sub

'Returns the number after Name on its line of a /proc file's Text ("MemAvailable:     5439872 kB"): the kilobytes, or
'-1 when the line or its number is missing. A run-time error (a Mid$ with no memory for its character: error 7) gives
'-1 too: until fix round 6 of 0.0.298 the statement was skipped, Digit kept the digit before, and a wrong number came
'that looked right.
Private Function ProcKilobytes(ByVal Text As String, ByVal Name As String) As LongLong
  Dim Place As Long
  Dim Digit As Long
  Dim Value As LongLong
  Dim Found As Boolean

  On Error GoTo Failed
  ProcKilobytes = -1
  Place = InStr(vbLf & Text, vbLf & Name)
  If (Place = 0) Then Exit Function
  Place = (Place + Len(Name))
  Do While (Mid$(Text, Place, 1) = " ") Or (Mid$(Text, Place, 1) = vbTab)
    Place = (Place + 1)
  Loop
  Do While (Place <= Len(Text))
    Digit = (AscW(Mid$(Text, Place, 1)) - 48)
    If ((Digit < 0) Or (Digit > 9)) Then Exit Do
    If (Value > 900719925474099) Then Exit Function
    Value = ((Value * 10) + Digit)
    Found = True
    Place = (Place + 1)
  Loop
  If Found Then ProcKilobytes = Value
  Exit Function

Failed:
  ProcKilobytes = -1
End Function

'Reads a whole file into Bytes (from 0) and sets Count. Returns 0 or errno. A file of the /proc kind, whose size
'reads as 0, is read until its end.
Public Function HostReadFile(ByVal Path As String, Bytes() As Byte, ByRef Count As Long) As Long
  Dim CPath() As Byte
  Dim Fd As Long
  Dim Size As LongLong
  Dim Done As LongPtr

  On Error GoTo Failed
  Count = 0
  Fd = -1
  If Not CText(Path, CPath) Then
    HostReadFile = ERRNO_EPERM
    Exit Function
  End If
  Fd = LibcOpen(VarPtr(CPath(0)), (OPEN_READ Or OPEN_NO_INHERIT), 0)
  If (Fd < 0) Then
    HostReadFile = Err.LastDllError
    Exit Function
  End If
  Size = LibcSeek(Fd, 0, 2)
  Call LibcSeek(Fd, 0, 0)
  If (Size > &H40000000) Then
    Call LibcClose(Fd)
    HostReadFile = ERRNO_EFBIG   'over 1 GB: as the seed, whose callers count in a Long
    Exit Function
  End If
  If (Size < READ_CHUNK) Then Size = READ_CHUNK
  ReDim Bytes(0 To (Size - 1)) As Byte
  Do
    If ((Count + READ_CHUNK) > (UBound(Bytes) + 1)) Then
      If ((UBound(Bytes) + 1) > &H40000000) Then
        HostReadFile = ERRNO_EFBIG
        Exit Do
      End If
      ReDim Preserve Bytes(0 To (((UBound(Bytes) + 1) * 2) - 1)) As Byte
    End If
    Done = LibcRead(Fd, VarPtr(Bytes(Count)), READ_CHUNK)
    If (Done < 0) Then
      If (Err.LastDllError <> ERRNO_EINTR) Then
        HostReadFile = Err.LastDllError
        Exit Do
      End If
    ElseIf (Done = 0) Then
      Exit Do
    Else
      Count = (Count + Done)
    End If
  Loop
  Call LibcClose(Fd)
  Exit Function

Failed:
  'The file is closed first: while FaultsReturn is above 0 the two calls return, and so does this, with ENOMEM (the
  'caller takes nothing read).
  If (Fd >= 0) Then Call LibcClose(Fd)
  Fd = -1
  EndForFault Err.Number, "read a file"
  EndWithMemoryLine
  Count = 0
  HostReadFile = ERRNO_ENOMEM
End Function

'Writes Count bytes to a file, replacing it. Returns 0 or errno.
Public Function HostWriteFile(ByVal Path As String, Bytes() As Byte, ByVal Count As Long) As Long
  HostWriteFile = WriteNewFile(Path, Bytes, Count, FILE_MODE)
End Function

'Writes Count bytes to a file with the mode Mode (less the umask) when it is new, replacing it. Returns 0 or errno.
Private Function WriteNewFile(ByVal Path As String, Bytes() As Byte, ByVal Count As Long, ByVal Mode As Long) As Long
  Dim CPath() As Byte
  Dim Fd As Long

  If Not CText(Path, CPath) Then
    WriteNewFile = ERRNO_EPERM
    Exit Function
  End If
  Fd = LibcOpen(VarPtr(CPath(0)), (OPEN_WRITE Or OPEN_CREATE Or OPEN_TRUNCATE Or OPEN_NO_INHERIT), Mode)
  If (Fd < 0) Then
    WriteNewFile = Err.LastDllError
    Exit Function
  End If
  If (Count > 0) Then WriteNewFile = WriteAll(Fd, Bytes, Count)
  If (LibcClose(Fd) <> 0) Then
    If (WriteNewFile = 0) Then WriteNewFile = Err.LastDllError
  End If
End Function

'Adds Count bytes to the end of a file, making it when it is not there (the String constants' data, modEmit:
'WriteStreamedStrings). Returns 0 or errno.
Public Function HostAppendFile(ByVal Path As String, Bytes() As Byte, ByVal Count As Long) As Long
  Dim CPath() As Byte
  Dim Fd As Long

  If Not CText(Path, CPath) Then
    HostAppendFile = ERRNO_EPERM
    Exit Function
  End If
  Fd = LibcOpen(VarPtr(CPath(0)), (OPEN_WRITE Or OPEN_CREATE Or OPEN_APPEND Or OPEN_NO_INHERIT), FILE_MODE)
  If (Fd < 0) Then
    HostAppendFile = Err.LastDllError
    Exit Function
  End If
  If (Count > 0) Then HostAppendFile = WriteAll(Fd, Bytes, Count)
  If (LibcClose(Fd) <> 0) Then
    If (HostAppendFile = 0) Then HostAppendFile = Err.LastDllError
  End If
End Function

'Writes text to a file as UTF-8, replacing it. Returns 0 or errno.
Public Function HostWriteTextFile(ByVal Path As String, ByVal Text As String) As Long
  Dim Bytes() As Byte
  Dim Count As Long

  'Minus a run-time error's number when the text could not be made UTF-8 (EncodeUtf8), also when this statement was
  'skipped: never an empty file instead (0.0.298).
  Count = -7
  Count = EncodeUtf8(Text, Bytes)
  If (Count < 0) Then
    EndForFault -Count, "write a file"
    EndWithMemoryLine
  End If
  HostWriteTextFile = HostWriteFile(Path, Bytes, Count)
End Function

'Writes the texts in Parts, one after the other, to a file as UTF-8, replacing it, without joining them into one
'String (a long program's IR is pieces of tens of MB): each is converted and written in turn.
'Returns 0 or errno, or minus the number of a run-time error (without memory for a piece's bytes: -7), which
'WriteBuildFile reports as such (0.0.295).
Public Function HostWriteTextParts(ByVal Path As String, Parts() As String) As Long
  HostWriteTextParts = WriteTextParts(Path, Parts, False)
End Function

'Adds the texts in Parts, one after the other, as UTF-8 to the end of a file HostWriteTextParts wrote (a String
'constant's data in pieces, written after the rest of the IR: modEmit, WriteStreamedStrings; 0.0.295). Returns 0 or errno,
'or minus the number of a run-time error, as HostWriteTextParts.
Public Function HostAppendTextParts(ByVal Path As String, Parts() As String) As Long
  HostAppendTextParts = WriteTextParts(Path, Parts, True)
End Function

'Writes Parts to a file as HostWriteTextParts says, replacing it, or after its end when Append is True.
Private Function WriteTextParts(ByVal Path As String, Parts() As String, ByVal Append As Boolean) As Long
  Dim CPath() As Byte
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Index As Long
  Dim Fd As Long
  Dim ErrorCode As Long
  Dim Flags As Long

  Flags = (OPEN_WRITE Or OPEN_NO_INHERIT)
  If Append Then Flags = (Flags Or OPEN_APPEND) Else Flags = (Flags Or OPEN_CREATE Or OPEN_TRUNCATE)
  If Not CText(Path, CPath) Then
    WriteTextParts = ERRNO_EPERM
    Exit Function
  End If
  Fd = LibcOpen(VarPtr(CPath(0)), Flags, FILE_MODE)
  If (Fd < 0) Then
    WriteTextParts = Err.LastDllError
    Exit Function
  End If
  On Error GoTo Failed
  For Index = LBound(Parts) To UBound(Parts)
    If (Len(Parts(Index)) > 0) Then
      Count = EncodeUtf8(Parts(Index), Bytes)
      If (Count < 0) Then Err.Raise -Count
      If (Count > 0) Then ErrorCode = WriteAll(Fd, Bytes, Count)
      If (ErrorCode <> 0) Then Exit For
    End If
  Next Index
  If (LibcClose(Fd) <> 0) Then
    If (ErrorCode = 0) Then ErrorCode = Err.LastDllError
  End If
  WriteTextParts = ErrorCode
  Exit Function

Failed:
  'A run-time error (no memory for a piece's bytes: 7, or 14 in VB6; any other is a fault in UBE): minus its number,
  'which WriteBuildFile reports (an error goes up one level only in the self-built compiler, so it is not raised).
  ErrorCode = Err.Number
  Call LibcClose(Fd)
  WriteTextParts = -ErrorCode
End Function

'Converts bytes in the machine's code page into text (a source file that is not UTF-8): Windows-1252 on Linux,
'to match files from Windows (LANGUAGE.md "Linux"); its five bytes without a character stay as the same unit,
'as Windows' MultiByteToWideChar gives them.
Public Function HostCodePageToText(Bytes() As Byte, ByVal Count As Long) As String
  Dim Units() As Integer
  Dim Index As Long
  Dim Text As String

  On Error GoTo Failed
  If (Count <= 0) Then Exit Function
  ReDim Units(0 To (Count - 1)) As Integer
  For Index = 0 To (Count - 1)
    Units(Index) = UnitOf(AnsiUnit(Bytes(Index)))
  Next Index
  Text = String$(Count, 0)
  Call LibcMemMove(StrPtr(Text), VarPtr(Units(0)), (Count * 2))
  HostCodePageToText = Text
  Exit Function

Failed:
  EndForFault Err.Number, "read text in the code page"
  EndWithMemoryLine
End Function

'Returns the character (UTF-16 unit) of a byte in Windows-1252.
Private Function AnsiUnit(ByVal Code As Long) As Long
  If ((Code < &H80&) Or (Code > &H9F&)) Then
    AnsiUnit = Code
    Exit Function
  End If
  Select Case Code
    Case &H80&: AnsiUnit = &H20AC&
    Case &H82&: AnsiUnit = &H201A&
    Case &H83&: AnsiUnit = &H192&
    Case &H84&: AnsiUnit = &H201E&
    Case &H85&: AnsiUnit = &H2026&
    Case &H86&: AnsiUnit = &H2020&
    Case &H87&: AnsiUnit = &H2021&
    Case &H88&: AnsiUnit = &H2C6&
    Case &H89&: AnsiUnit = &H2030&
    Case &H8A&: AnsiUnit = &H160&
    Case &H8B&: AnsiUnit = &H2039&
    Case &H8C&: AnsiUnit = &H152&
    Case &H8E&: AnsiUnit = &H17D&
    Case &H91&: AnsiUnit = &H2018&
    Case &H92&: AnsiUnit = &H2019&
    Case &H93&: AnsiUnit = &H201C&
    Case &H94&: AnsiUnit = &H201D&
    Case &H95&: AnsiUnit = &H2022&
    Case &H96&: AnsiUnit = &H2013&
    Case &H97&: AnsiUnit = &H2014&
    Case &H98&: AnsiUnit = &H2DC&
    Case &H99&: AnsiUnit = &H2122&
    Case &H9A&: AnsiUnit = &H161&
    Case &H9B&: AnsiUnit = &H203A&
    Case &H9C&: AnsiUnit = &H153&
    Case &H9E&: AnsiUnit = &H17E&
    Case &H9F&: AnsiUnit = &H178&
    Case Else: AnsiUnit = Code
  End Select
End Function

'Deletes a file; a file that does not exist is no error.
Public Sub HostDeleteFile(ByVal Path As String)
  Dim CPath() As Byte

  If CText(Path, CPath) Then Call LibcUnlink(VarPtr(CPath(0)))
End Sub

'Moves a file to Target, replacing a file there, also onto another disk (it is copied then, as a program:
'what is moved is the program LLVM made). Returns 0 or errno; Target is untouched when it fails, but for a copy
'that fails: the old Target is already unlinked then, and a part of the new one may be left.
Public Function HostMoveFile(ByVal Source As String, ByVal Target As String) As Long
  Dim CSource() As Byte
  Dim CTarget() As Byte
  Dim Bytes() As Byte
  Dim Count As Long
  Dim ErrorCode As Long

  If Not (CText(Source, CSource) And CText(Target, CTarget)) Then
    HostMoveFile = ERRNO_EPERM
    Exit Function
  End If
  If (LibcRename(VarPtr(CSource(0)), VarPtr(CTarget(0))) = 0) Then Exit Function
  ErrorCode = Err.LastDllError
  If (ErrorCode <> ERRNO_EXDEV) Then
    HostMoveFile = ErrorCode
    Exit Function
  End If
  ErrorCode = HostReadFile(Source, Bytes, Count)
  If (ErrorCode = 0) Then
    'The file there is unlinked first (a program still running from it keeps running from the old file), so the
    'new file is a new file: it gets rwx less the umask, not the mode or owner the old one had.
    Call LibcUnlink(VarPtr(CTarget(0)))
    ErrorCode = WriteNewFile(Target, Bytes, Count, PROGRAM_MODE)
  End If
  If (ErrorCode = 0) Then Call LibcUnlink(VarPtr(CSource(0)))
  HostMoveFile = ErrorCode
End Function

'Creates a new, empty folder for temporary files (in TMPDIR, else /tmp) and returns its path with / at the end
'("" when it fails).
Public Function HostNewTempFolder() As String
  Dim Temp As String
  Dim Path As String
  Dim CPath() As Byte
  Dim Attempt As Long

  Temp = HostEnvironment("TMPDIR")
  If (Len(Temp) = 0) Then Temp = "/tmp"
  If (Right$(Temp, 1) <> "/") Then Temp = Temp & "/"
  RemoveLeftFolders Temp
  For Attempt = 1 To 100
    Path = Temp & "ube-" & CStr(LibcGetPid()) & "-" & Hex$(Ticks()) & "-" & CStr(Attempt)
    If CText(Path, CPath) Then
      If (LibcMkdir(VarPtr(CPath(0)), FOLDER_MODE) = 0) Then
        CompileTempFolder = Path
        HostNewTempFolder = Path & "/"
        Exit Function
      End If
    End If
  Next Attempt
End Function

'Returns the milliseconds the system has run, in 32 bits (CLOCK_MONOTONIC), as Windows' GetTickCount.
Private Function Ticks() As Long
  Dim Place(0 To 1) As LongLong

  If (LibcClockGetTime(1, VarPtr(Place(0))) <> 0) Then Exit Function
  Ticks = CLng((((Place(0) * 1000) + (Place(1) \ 1000000)) And &H7FFFFFFF))
End Function

'Removes the work folders that stopped compilers left in Temp (the temporary folder, ending in /): a compiler
'that is stopped, by the user or a time limit, cannot remove its own. Only folders named as HostNewTempFolder
'names them, ube-<process>-<hex>-<n>, whose process has ended, and only when they hold files alone.
Private Sub RemoveLeftFolders(ByVal Temp As String)
  Dim Names() As String
  Dim Count As Long
  Dim Index As Long

  Count = FolderEntries(Temp, Names, True)
  For Index = 0 To (Count - 1)
    If IsLeftFolder(Names(Index)) Then RemoveLeftFolder Temp & Names(Index)
  Next Index
End Sub

'Fills Names (from 0) with the names in the folder Path, its folders (Folders True) or the rest (False), "." and
'".." left out; returns their number.
Private Function FolderEntries(ByVal Path As String, Names() As String, ByVal Folders As Boolean) As Long
  Dim CPath() As Byte
  Dim Folder As LongPtr
  Dim Entry As LongPtr
  Dim Name As String
  Dim Count As Long

  On Error GoTo Failed
  If Not CText(Path, CPath) Then Exit Function
  Folder = LibcOpenDir(VarPtr(CPath(0)))
  If (Folder = 0) Then Exit Function
  ReDim Names(0 To 15) As String
  Do
    Entry = LibcReadDir(Folder)
    If (Entry = 0) Then Exit Do
    Name = TextOfC(Entry + DIRENT_NAME)
    If ((Name <> ".") And (Name <> "..")) Then
      If ((PeekByte(Entry + DIRENT_TYPE) = DIRENT_FOLDER) = Folders) Then
        If (Count > UBound(Names)) Then ReDim Preserve Names(0 To ((Count * 2) - 1)) As String
        Names(Count) = Name
        Count = (Count + 1)
      End If
    End If
  Loop
  Call LibcCloseDir(Folder)
  FolderEntries = Count
  Exit Function

Failed:
  EndForFault Err.Number, "remove folders stopped compilers left"
  EndWithMemoryLine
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
  If (Process = LibcGetPid()) Then Exit Function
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

'Tells whether the process with the number Process is running (kill with signal 0). One the system will not let
'this process signal (EPERM) counts as running; only a number no process has is not.
Private Function IsProcessRunning(ByVal Process As Long) As Boolean
  If (Process <= 0) Then Exit Function
  If (LibcKill(Process, 0) = 0) Then
    IsProcessRunning = True
  Else
    IsProcessRunning = (Err.LastDllError = ERRNO_EPERM)
  End If
End Function

'Removes the folder Path with the files in it; one with a folder inside is not a compiler's and is kept, and
'so is one whose files cannot be deleted.
Private Sub RemoveLeftFolder(ByVal Path As String)
  Dim Names() As String
  Dim Count As Long
  Dim Index As Long

  If (FolderEntries(Path, Names, True) > 0) Then Exit Sub
  Count = FolderEntries(Path, Names, False)
  For Index = 0 To (Count - 1)
    HostDeleteFile Path & "/" & Names(Index)
  Next Index
  HostRemoveFolder Path
End Sub

'Removes an empty folder.
Public Sub HostRemoveFolder(ByVal Path As String)
  Dim CPath() As Byte

  If ((Len(CompileTempFolder) > 0) And ((Path = CompileTempFolder) Or (Path = (CompileTempFolder & "/")))) Then CompileTempFolder = ""
  If (Right$(Path, 1) = "/") Then Path = Left$(Path, (Len(Path) - 1))
  If CText(Path, CPath) Then Call LibcRmdir(VarPtr(CPath(0)))
End Sub

'Returns the value of an environment variable ("" when it is not set).
Public Function HostEnvironment(ByVal Name As String) As String
  Dim CName() As Byte

  If Not CText(Name, CName) Then Exit Function
  HostEnvironment = TextOfC(LibcGetEnv(VarPtr(CName(0))))
End Function

'Runs a program, waits for it and collects what it writes to standard output and error (standard input is
'/dev/null). Arguments is one text as on Windows' command line: split at spaces, a part in double quotes kept
'whole. Sets ExitCode (128 + the signal for a program a signal ended) and Output. Returns 0, errno when the
'program could not be started (EINVAL for a path or argument holding ChrW$(0), which Linux cannot be given), or
'minus the number of a run-time error (without memory: -7; RunTool says it). WorkFolder is the folder it runs in:
'LLVM's tools are given the names of their files there, as a path with a % in it (in TMPDIR) made them fail. It
'goes there through posix_spawn_file_actions_addchdir_np (glibc 2.29 and later; UBE needs 2.34, README). A ProgramPath
'that does not start with / is made whole first, from the compiler's own current folder.
Public Function HostRunProgram(ByVal ProgramPath As String, ByVal Arguments As String, ByVal WorkFolder As String, ByRef ExitCode As Long, ByRef Output As String) As Long
  Dim Parts() As String
  Dim PartCount As Long
  Dim Argv() As String
  Dim ArgCount As Long
  Dim Texts() As Byte
  Dim Places() As LongPtr
  Dim Offsets() As Long
  Dim Used As Long
  Dim Index As Long
  Dim Actions() As Byte
  Dim ActionsMade As Boolean
  Dim Ends(0 To 1) As Long
  Dim Process As Long
  Dim Status As Long
  Dim ErrorCode As Long
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Done As LongPtr
  Dim CNull() As Byte
  Dim CEnviron() As Byte
  Dim EnvironPlace As LongPtr
  Dim Environment As LongPtr
  Dim CWork() As Byte
  Dim Here() As Byte
  Dim KeptStack As LongLong
  Dim StackGiven As Boolean

  Output = ""
  ExitCode = -1
  Ends(0) = -1
  Ends(1) = -1
  On Error GoTo Failed
  If (Left$(ProgramPath, 1) <> "/") Then
    ReDim Here(0 To 4095) As Byte
    If (LibcGetCwd(VarPtr(Here(0)), 4096) = 0) Then
      HostRunProgram = Err.LastDllError
      Exit Function
    End If
    ProgramPath = TextOfC(VarPtr(Here(0))) & "/" & ProgramPath
  End If
  If Not CText(WorkFolder, CWork) Then
    HostRunProgram = ERRNO_EINVAL
    Exit Function
  End If
  'argv: the program's path, then the parts.
  PartCount = SplitArguments(Arguments, Parts)
  ReDim Argv(0 To PartCount) As String
  Argv(0) = ProgramPath
  ArgCount = 1
  For Index = 0 To (PartCount - 1)
    Argv(ArgCount + Index) = Parts(Index)
  Next Index
  ArgCount = (ArgCount + PartCount)
  'Each as UTF-8 ending in a 0 in one block, and a null at the end of the list of their places.
  ReDim Offsets(0 To (ArgCount - 1)) As Long
  ReDim Texts(0 To 0) As Byte
  For Index = 0 To (ArgCount - 1)
    If (InStr(Argv(Index), ChrW$(0)) > 0) Then
      HostRunProgram = ERRNO_EINVAL
      Exit Function
    End If
    Offsets(Index) = Used
    Used = AppendC(Texts, Used, Argv(Index))
  Next Index
  ReDim Places(0 To ArgCount) As LongPtr
  For Index = 0 To (ArgCount - 1)
    Places(Index) = VarPtr(Texts(Offsets(Index)))
  Next Index
  If Not CText("/dev/null", CNull) Then
    HostRunProgram = ERRNO_EINVAL
    Exit Function
  End If
  'The environment the compiler has (environ, found by name with dlsym: a Declare cannot name a variable).
  If Not CText("environ", CEnviron) Then
    HostRunProgram = ERRNO_EINVAL
    Exit Function
  End If
  EnvironPlace = LibcDlSym(0, VarPtr(CEnviron(0)))
  If (EnvironPlace = 0) Then
    HostRunProgram = ERRNO_ENOSYS
    Exit Function
  End If
  Environment = PeekLongPtr(EnvironPlace)

  If (LibcPipe2(VarPtr(Ends(0)), OPEN_NO_INHERIT) <> 0) Then
    HostRunProgram = Err.LastDllError
    Ends(0) = -1
    Ends(1) = -1
    Exit Function
  End If
  ReDim Actions(0 To (ACTIONS_BYTES - 1)) As Byte
  Call LibcActionsInit(VarPtr(Actions(0)))
  ActionsMade = True
  Call LibcActionsOpen(VarPtr(Actions(0)), 0, VarPtr(CNull(0)), OPEN_READ, 0)
  Call LibcActionsDup2(VarPtr(Actions(0)), Ends(1), 1)
  Call LibcActionsDup2(VarPtr(Actions(0)), Ends(1), 2)
  ErrorCode = LibcActionsChdir(VarPtr(Actions(0)), VarPtr(CWork(0)))
  If (ErrorCode <> 0) Then
    Call LibcActionsDestroy(VarPtr(Actions(0)))
    Call LibcClose(Ends(0))
    Call LibcClose(Ends(1))
    HostRunProgram = ErrorCode
    Exit Function
  End If
  'The program gets the data limit the compiler was started with, not the compiler's bound (BoundMemory): posix_spawn
  'returns once the program runs on its own (the child of clone with CLONE_VFORK has called execve), with the limits
  'it took when it was made, so the bound is taken again at once. This assumes one thread: the compiler starts its
  'tools one after another, one compile per process (see UserLimitRead); a threaded compiler must hold one lock around
  'these. The same for the stack limit: the program gets the one the compiler was started with (GiveUserStackLimit).
  RestoreMemoryLimit
  StackGiven = GiveUserStackLimit(KeptStack)
  ErrorCode = LibcSpawn(VarPtr(Process), VarPtr(Texts(0)), VarPtr(Actions(0)), 0, VarPtr(Places(0)), Environment)
  'From here until it is waited for, the started program is the host's running child (RunningChild): whatever ends the
  'compile ends it first (EndRunningChild).
  If (ErrorCode = 0) Then RunningChild = Process
  If StackGiven Then KeepStackLimit KeptStack
  BoundMemory
  Call LibcActionsDestroy(VarPtr(Actions(0)))
  ActionsMade = False
  Call LibcClose(Ends(1))
  Ends(1) = -1
  If (ErrorCode <> 0) Then
    Process = 0
    Call LibcClose(Ends(0))
    HostRunProgram = ErrorCode
    Exit Function
  End If

  ReDim Bytes(0 To (READ_CHUNK - 1)) As Byte
  Do
    If ((Count + READ_CHUNK) > (UBound(Bytes) + 1)) Then ReDim Preserve Bytes(0 To (((UBound(Bytes) + 1) * 2) - 1)) As Byte
    Done = LibcRead(Ends(0), VarPtr(Bytes(Count)), READ_CHUNK)
    If (Done < 0) Then
      If (Err.LastDllError <> ERRNO_EINTR) Then Exit Do
    ElseIf (Done = 0) Then
      Exit Do
    Else
      Count = (Count + Done)
    End If
  Loop
  Call LibcClose(Ends(0))
  Ends(0) = -1

  WaitForProcess Process, Status
  Process = 0
  RunningChild = 0
  If ((Status And &H7F&) = 0) Then
    ExitCode = ((Status \ 256) And &HFF&)
  Else
    ExitCode = (128 + (Status And &H7F&))
  End If
  'Linux's tools write UTF-8.
  Output = TextOfUtf8(Bytes, 0, Count)
  Exit Function

Failed:
  'A run-time error in a statement of this routine (no memory for the arguments' lists or the output: 7; any other is a
  'fault in UBE): the pipe and the actions are given back, a started program is ended (SIGKILL) and waited for
  '(EndRunningChild), and minus the error's number is returned (an error goes up one level only in the self-built
  'compiler, so it is not raised); RunTool says it. The helpers this routine calls that make a buffer for libc (CText,
  'TextOfC, AppendC, SplitArguments, TextOfUtf8) do not come here: they end the compile themselves (EndForFault, which
  'ends the running child too).
  ErrorCode = Err.Number
  If ActionsMade Then Call LibcActionsDestroy(VarPtr(Actions(0)))
  If (Ends(1) >= 0) Then Call LibcClose(Ends(1))
  If (Ends(0) >= 0) Then Call LibcClose(Ends(0))
  EndRunningChild
  ExitCode = -1
  Output = ""
  HostRunProgram = -ErrorCode
End Function

'Waits until the program Process has ended (waitpid, tried again when a signal breaks the wait) and sets its Status.
Private Sub WaitForProcess(ByVal Process As Long, ByRef Status As Long)
  Do
    If (LibcWaitPid(Process, Status, 0) = Process) Then Exit Do
    If (Err.LastDllError <> ERRNO_EINTR) Then Exit Do
  Loop
End Sub

'Ends the host's running child, the program HostRunProgram started and has not waited for yet (RunningChild), and waits
'for it: called by HostRunProgram's handler and by every end of the compile after a fault (HostEndAfterFault,
'EndForFault, EndWithMemoryLine) before the temporary folder is removed or the compile started once more, so that no
'clang or ld.lld is left running (fix round 5 of 0.0.298: a fault in BoundMemory, just after posix_spawn, ended the
'compile with the tool still running). Needs no memory: kill and waitpid only.
Private Sub EndRunningChild()
  Dim Status As Long
  Dim Child As Long

  If (RunningChild <= 0) Then Exit Sub
  Child = RunningChild
  RunningChild = 0
  Call LibcKill(Child, SIGNAL_KILL)
  WaitForProcess Child, Status
End Sub

'Tells whether an error code HostRunProgram gave means that the system had no memory left to start the program
'(ENOMEM). RunTool then says so, with exit code 2, as for a tool that ran out of memory.
Public Function HostIsMemoryError(ByVal ErrorCode As Long) As Boolean
  HostIsMemoryError = (ErrorCode = ERRNO_ENOMEM)
End Function

'Tells whether an error code HostRunProgram gave means that the system lets no more processes be started: EAGAIN, from
'the clone of posix_spawn (fork(2): the user's limit of processes, RLIMIT_NPROC, or the system's limit of processes or
'threads was reached). It is no memory error (fifth fix round of 0.0.296): with memory free, ulimit -u 1 gives it.
'RunTool then says so, with exit code 2.
Public Function HostIsProcessLimitError(ByVal ErrorCode As Long) As Boolean
  HostIsProcessLimitError = (ErrorCode = ERRNO_EAGAIN)
End Function

'Tells whether an error code HostRunProgram gave means that the system cannot start the program for a reason of the
'tool or the machine: ENOENT (the file or a library path is not there), EACCES (it may not be run) or ENOEXEC (it is no
'program). RunTool then says that the tool could not be started, with exit code 2; any other start error is a fault in
'UBE (EINVAL for a ChrW$(0) in a path or argument the compiler made, ENOSYS when environ is not found) and stays an
'internal error. Fix round 7 of 0.0.298: an explicit list, as round 6 made every start error exit code 2.
Public Function HostIsStartError(ByVal ErrorCode As Long) As Boolean
  HostIsStartError = ((ErrorCode = ERRNO_ENOENT) Or (ErrorCode = ERRNO_EACCES) Or (ErrorCode = ERRNO_ENOEXEC))
End Function

'Tells whether a tool that ended with ExitCode was ended by the system because it got no more memory. Linux gives no
'such status (the tool writes its own words, or a signal ends it): always False. Windows' host knows one (0xC000012D).
Public Function HostToolOutOfMemory(ByVal ExitCode As Long) As Boolean
  HostToolOutOfMemory = False
End Function

'Tells whether a tool that ended with ExitCode and Output could not be started because Linux' loader could not load it:
'the loader ends it with 127 and "<tool>: error while loading shared libraries: <library>: <why>" (a library missing,
'damaged, on a noexec mount, or not mappable under ulimit -v). RunTool then says the tool could not be started, with the
'loader's own words, and exit code 2. Why the loader failed is not guessed: fix round 5 of 0.0.298 deleted the check
'that called some of these failures a lack of memory (three reviews in a row found a hole in it).
Public Function HostToolNotLoaded(ByVal ExitCode As Long, Output As String) As Boolean
  If (ExitCode <> 127) Then Exit Function
  HostToolNotLoaded = (InStr(Output, "error while loading shared libraries: ") > 0)
End Function

'Returns why the system could not load a tool HostToolNotLoaded named: on Linux the loader's own words, its Output; ""
'when the copy gets no memory.
Public Function HostToolNotLoadedText(ByVal ExitCode As Long, Output As String) As String
  On Error GoTo Failed
  HostToolNotLoadedText = Output
  Exit Function

Failed:
  HostToolNotLoadedText = ""
End Function

'Splits a command line's text into its parts (Parts, from 0) at spaces; a part in double quotes keeps its spaces
'(the quotes are left out). Returns the number of parts.
Private Function SplitArguments(ByVal Text As String, Parts() As String) As Long
  Dim Position As Long
  Dim Character As String
  Dim Part As String
  Dim InQuotes As Boolean
  Dim HasPart As Boolean
  Dim Count As Long

  On Error GoTo Failed
  ReDim Parts(0 To 15) As String
  For Position = 1 To (Len(Text) + 1)
    If (Position <= Len(Text)) Then Character = Mid$(Text, Position, 1) Else Character = " "
    If (Character = """") Then
      InQuotes = Not InQuotes
      HasPart = True
    ElseIf ((Character = " ") And Not InQuotes) Then
      If HasPart Then
        If (Count > UBound(Parts)) Then ReDim Preserve Parts(0 To ((Count * 2) - 1)) As String
        Parts(Count) = Part
        Count = (Count + 1)
        Part = ""
        HasPart = False
      End If
    Else
      Part = Part & Character
      HasPart = True
    End If
  Next Position
  SplitArguments = Count
  Exit Function

Failed:
  EndForFault Err.Number, "run an LLVM tool"
  EndWithMemoryLine
End Function

'Writes Text as UTF-8 and a 0 into Bytes from Start (growing it); returns where the next text starts.
Private Function AppendC(Bytes() As Byte, ByVal Start As Long, ByVal Text As String) As Long
  Dim Encoded() As Byte
  Dim Count As Long
  Dim Index As Long

  On Error GoTo Failed
  Count = EncodeUtf8(Text, Encoded)
  If (Count < 0) Then Err.Raise -Count
  If ((Start + Count) > UBound(Bytes)) Then ReDim Preserve Bytes(0 To (Start + Count)) As Byte
  For Index = 0 To (Count - 1)
    Bytes(Start + Index) = Encoded(Index)
  Next Index
  Bytes(Start + Count) = 0
  AppendC = (Start + Count + 1)
  Exit Function

Failed:
  EndForFault Err.Number, "run an LLVM tool"
  EndWithMemoryLine
End Function

'Returns the path of the library's project file (std-lib/UBECore.vbp): in the compiler's own folder or one
'folder up (the repository's layout). Returns "" when there is none, with the paths it tried, each in quotes,
'in Looked. The compiler's own path is /proc/self/exe's target.
Public Function HostFindLibrary(ByRef Looked As String) As String
  Dim Folder As String

  Looked = ""
  Folder = ParentFolder(OwnPath())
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
End Function

'Returns the compiler's own path (the target of /proc/self/exe), or "".
Private Function OwnPath() As String
  Dim CLink() As Byte
  Dim Buffer() As Byte
  Dim Length As LongPtr

  On Error GoTo Failed
  If Not CText("/proc/self/exe", CLink) Then Exit Function
  ReDim Buffer(0 To 4095) As Byte
  Length = LibcReadLink(VarPtr(CLink(0)), VarPtr(Buffer(0)), 4096)
  If ((Length <= 0) Or (Length >= 4096)) Then Exit Function
  OwnPath = TextOfUtf8(Buffer, 0, CLng(Length))
  Exit Function

Failed:
  EndForFault Err.Number, "find the library"
  EndWithMemoryLine
End Function

'Returns the path of the project of the library's part for a system (Folder and ProjectFile, such as lin-lib
'and UBELin.vbp), from the path of the library's project file (HostFindLibrary). Whether it is there is checked
'by reading it.
Public Function HostPlatformLibrary(ByVal LibraryPath As String, ByVal Folder As String, ByVal ProjectFile As String) As String
  HostPlatformLibrary = ParentFolder(LibraryPath) & Folder & "/" & ProjectFile
End Function

'Returns a path a project file names as this system reads it: a project's paths may use \ (as VB6 writes them),
'which counts as / on Linux, so one project serves both systems (LANGUAGE.md "Linux").
Public Function HostProjectPath(ByVal Path As String) As String
  HostProjectPath = Replace(Path, "\", "/")
End Function

'Returns the name of the system the compiler runs on: a program is made for it unless the command line names
'another (modBuild's TargetOfName).
Public Function HostDefaultTarget() As String
  HostDefaultTarget = "linux"
End Function

'Returns LLVM's bin folder with / at the end: the first folder PATH names that holds both clang and ld.lld as programs
'the compiler may run, as a shell finds programs (Linux's LLVM packages put them in /usr/bin; an LLVM elsewhere is
'found through PATH). As bash and dash do (seen on Linux Mint 22.2, 2026-12-21): a file without the right to run it
'is passed over; an empty entry, and a PATH that is set but empty, is the current folder; without PATH, the folders
'those shells give PATH when it is missing. "" when no folder holds both.
Public Function HostLlvmFolder() As String
  Dim CName() As Byte
  Dim Place As LongPtr
  Dim Folders As String
  Dim Folder As String
  Dim Start As Long
  Dim Ends As Long

  If Not CText("PATH", CName) Then Exit Function
  Place = LibcGetEnv(VarPtr(CName(0)))
  If (Place = 0) Then
    Folders = SHELL_PATH
  Else
    Folders = TextOfC(Place)
  End If
  Start = 1
  Do While (Start <= (Len(Folders) + 1))
    Ends = InStr(Start, Folders, ":")
    If (Ends = 0) Then Ends = (Len(Folders) + 1)
    Folder = Mid$(Folders, Start, (Ends - Start))
    If (Len(Folder) = 0) Then Folder = "."
    If (Right$(Folder, 1) <> "/") Then Folder = Folder & "/"
    If (IsProgram(Folder & "clang") And IsProgram(Folder & "ld.lld")) Then
      HostLlvmFolder = Folder
      Exit Function
    End If
    Start = (Ends + 1)
  Loop
End Function

'Says where HostLlvmFolder looks, for the message when LLVM is not there (0.0.293; it showed ("") for an empty or
'missing PATH): the folders PATH names, the current folder for a PATH that is set but empty, or the folders a shell
'searches when PATH is not set.
Public Function HostLlvmSearched() As String
  Dim CName() As Byte
  Dim Place As LongPtr
  Dim Folders As String
  Dim Buffer() As Byte
  Dim Here As String

  On Error GoTo Failed
  If Not CText("PATH", CName) Then Exit Function
  Place = LibcGetEnv(VarPtr(CName(0)))
  If (Place = 0) Then
    HostLlvmSearched = "the folders a shell searches when PATH is not set (""" & SHELL_PATH & """)"
    Exit Function
  End If
  Folders = TextOfC(Place)
  If (Len(Folders) > 0) Then
    HostLlvmSearched = "any folder PATH names (""" & Folders & """)"
    Exit Function
  End If
  ReDim Buffer(0 To 4095) As Byte
  If (LibcGetCwd(VarPtr(Buffer(0)), 4096) <> 0) Then Here = TextOfC(VarPtr(Buffer(0)))
  If (Len(Here) > 0) Then
    HostLlvmSearched = "the current folder (""" & Here & """), the one folder an empty PATH names"
  Else
    HostLlvmSearched = "the current folder, the one folder an empty PATH names"
  End If
  Exit Function

Failed:
  EndForFault Err.Number, "find LLVM"
  EndWithMemoryLine
End Function

'Tells whether a path is a file the compiler has the right to run (access X_OK), as a shell needs to run it.
Private Function IsProgram(ByVal Path As String) As Boolean
  Dim CPath() As Byte

  If (HostPathKind(Path) <> PATH_FILE) Then Exit Function
  If Not CText(Path, CPath) Then Exit Function
  IsProgram = (LibcAccess(VarPtr(CPath(0)), ACCESS_RUN) = 0)
End Function

'Returns the path of one of LLVM's tools (its name, such as clang) in a folder: on Linux the name alone.
Public Function HostToolPath(ByVal Folder As String, ByVal Tool As String) As String
  HostToolPath = Folder & Tool
End Function

'Tells whether a folder (with / at the end) holds the library's project file; adds the path to Looked.
Private Function TryLibrary(ByVal Folder As String, ByRef Looked As String) As Boolean
  If (Len(Looked) > 0) Then Looked = Looked & ", "
  Looked = Looked & """" & Folder & LIBRARY_PROJECT & """"
  TryLibrary = (HostPathKind(Folder & LIBRARY_PROJECT) = PATH_FILE)
End Function

'Returns the folder a path is in, with / at the end ("" when the path has no folder).
Private Function ParentFolder(ByVal Path As String) As String
  Dim Index As Long

  For Index = Len(Path) To 1 Step -1
    If (Mid$(Path, Index, 1) = "/") Then
      ParentFolder = Left$(Path, Index)
      Exit Function
    End If
  Next Index
End Function

'Tells whether the compiler runs in the VB6 IDE: the Linux compiler never does.
Public Function HostRunsInIDE() As Boolean
  HostRunsInIDE = False
End Function

'Ends the process with an exit code (Linux keeps its low 8 bits), after writing the messages HostWriteError kept.
Public Sub HostExit(ByVal ExitCode As Long)
  WriteHeldErrors
  LibcExit ExitCode
End Sub

'Ends the compile after a fault that ends it at once (Sub Main's handler, EndForFault), once its message is written:
'ends the host's running child (EndRunningChild), removes this compile's temporary folder with its files
'(CompileTempFolder), then goes the way every compile that ran out of memory goes (HostRetryCompile: when it ran out
'under the compiler's own bound and more memory is free now, it is started once more; else its kept messages are
'written), and ends the process with ExitCode. A fault while it does this (in a routine whose handler calls EndForFault)
'writes the kept messages and ends the process at once with the same exit code (EndingDepth), so nothing starts the end
'again.
Public Sub HostEndAfterFault(ByVal ExitCode As Long)
  On Error Resume Next
  If (EndingDepth = 0) Then
    EndingDepth = 1
    EndingExitCode = ExitCode
  End If
  EndRunningChild
  If (Len(CompileTempFolder) > 0) Then RemoveLeftFolder CompileTempFolder
  CompileTempFolder = ""
  HostRetryCompile ExitCode
  HostExit ExitCode
End Sub

'Ends the compile after a run-time error (Number) in a routine of the host (What: what it was doing): without memory
'(7; 14, out of string space, is taken the same, as on Windows) with the memory message and exit code 2, else as a
'fault in UBE (exit code 3), then as HostEndAfterFault says. The self-built compiler skips a statement that fails, so
'without a handler a ReDim or String$ that got no memory left the buffer empty or too small and libc was still given it
'(TextOfUtf8 would give a String of ChrW$(0)s). Each such routine has a handler that calls this and then
'EndWithMemoryLine, in case this call had no memory either. While FaultsReturn is above 0 it only notes the fault
'(FaultReturned) and returns: the helper gives its failure to its caller. A fault while the compile is being ended
'(EndingDepth 1) ends the running child, writes the messages kept so far and ends the process at once with the exit
'code already chosen; a fault in that (EndingDepth 2) ends it without a word. When the message cannot be made,
'MEMORY_LINE is written, and kept like the message while HostRetryCompile decides (fix round 4 of 0.0.298: it was
'written at once, then the compile could be started once more and succeed after it).
Private Sub EndForFault(ByVal Number As Long, ByVal What As String)
  Dim Message As String

  On Error Resume Next
  If (FaultsReturn > 0) Then
    FaultReturned = True
    Exit Sub
  End If
  If (EndingDepth > 0) Then
    'Known gap, left for 0.0.300: a fault here at EndingDepth 1 ends the process before HostEndAfterFault has removed
    'this compile's temporary folder (CompileTempFolder), which is left behind. 0.0.300 replaces this end path (errors go
    'up to Sub Main, which does the one cleanup).
    EndingDepth = (EndingDepth + 1)
    EndRunningChild
    If (EndingDepth = 2) Then WriteHeldErrors
    LibcExit EndingExitCode
  End If
  EndingDepth = 1
  If ((Number = 7) Or (Number = 14)) Then
    EndingExitCode = EXIT_CANNOT_RUN
    HostNoteOutOfMemory
    Message = CaughtErrorText(Number, "", What)
    WriteErrorLine Message
  Else
    EndingExitCode = EXIT_INTERNAL_ERROR
    Message = "Internal error " & CStr(Number) & " in UBE while trying to " & What & "."
    WriteMessageLine Message
  End If
  HostEndAfterFault EndingExitCode
  LibcExit EndingExitCode
End Sub

'Ends the compile when a handler's call of EndForFault was itself skipped (the text of what it was doing got no memory,
'so the compiler has none): the fixed line (MEMORY_LINE, kept with the other messages while HostRetryCompile decides)
'and exit code 2, then as HostEndAfterFault says. While FaultsReturn is above 0, or the compile is being ended already,
'as EndForFault does then. Until fix round 4 of 0.0.298 the handler went on to HostExit and the exit code came without
'a word.
Private Sub EndWithMemoryLine()
  On Error Resume Next
  If (FaultsReturn > 0) Then
    FaultReturned = True
    Exit Sub
  End If
  If (EndingDepth > 0) Then
    EndingDepth = (EndingDepth + 1)
    EndRunningChild
    If (EndingDepth = 2) Then WriteHeldErrors
    LibcExit EndingExitCode
  End If
  HostNoteOutOfMemory
  HostWriteMemoryLine
  HostEndAfterFault EXIT_CANNOT_RUN
  LibcExit EXIT_CANNOT_RUN
End Sub

'Makes Text UTF-8 bytes ending in a 0, for libc (CBytes from 0). Returns False when the text holds ChrW$(0),
'which a path or name cannot.
Private Function CText(ByVal Text As String, CBytes() As Byte) As Boolean
  Dim Count As Long

  On Error GoTo Failed
  If (InStr(Text, ChrW$(0)) > 0) Then Exit Function
  Count = EncodeUtf8(Text, CBytes)
  If (Count < 0) Then Err.Raise -Count
  If (Count = 0) Then ReDim CBytes(0 To 0) As Byte Else ReDim Preserve CBytes(0 To Count) As Byte
  CBytes(Count) = 0
  CText = True
  Exit Function

Failed:
  EndForFault Err.Number, "hand a path or name to the system"
  EndWithMemoryLine
End Function

'Returns the UTF-8 text libc gives at Address, up to its 0 ("" for no address).
Private Function TextOfC(ByVal Address As LongPtr) As String
  Dim Bytes() As Byte
  Dim Count As Long

  On Error GoTo Failed
  If (Address = 0) Then Exit Function
  Do While (PeekByte(Address + Count) <> 0)
    Count = (Count + 1)
  Loop
  If (Count = 0) Then Exit Function
  ReDim Bytes(0 To (Count - 1)) As Byte
  For Count = 0 To UBound(Bytes)
    Bytes(Count) = PeekByte(Address + Count)
  Next Count
  TextOfC = TextOfUtf8(Bytes, 0, (UBound(Bytes) + 1))
  Exit Function

Failed:
  EndForFault Err.Number, "read a text the system gave"
  EndWithMemoryLine
End Function

'Returns the text of Count bytes of UTF-8 from Bytes(Start); a byte that does not belong becomes U+FFFD, and a
'character beyond U+FFFF a surrogate pair.
Private Function TextOfUtf8(Bytes() As Byte, ByVal Start As Long, ByVal Count As Long) As String
  Dim Units() As Integer
  Dim Used As Long
  Dim Position As Long
  Dim Last As Long
  Dim Lead As Long
  Dim Code As Long
  Dim More As Long
  Dim Least As Long
  Dim Index As Long
  Dim Follow As Long
  Dim Text As String

  On Error GoTo Failed
  If (Count <= 0) Then Exit Function
  ReDim Units(0 To ((Count * 2) - 1)) As Integer
  Position = Start
  Last = (Start + Count)
  Do While (Position < Last)
    Lead = Bytes(Position)
    Position = (Position + 1)
    If (Lead < &H80&) Then
      Code = Lead
      More = 0
    ElseIf ((Lead >= &HC2&) And (Lead < &HE0&)) Then
      Code = (Lead And &H1F&)
      More = 1
      Least = &H80&
    ElseIf ((Lead >= &HE0&) And (Lead < &HF0&)) Then
      Code = (Lead And &HF&)
      More = 2
      Least = &H800&
    ElseIf ((Lead >= &HF0&) And (Lead < &HF5&)) Then
      Code = (Lead And 7&)
      More = 3
      Least = &H10000
    Else
      Code = &HFFFD&
      More = 0
    End If
    For Index = 1 To More
      If (Position >= Last) Then
        Code = &HFFFD&
        Exit For
      End If
      Follow = Bytes(Position)
      If ((Follow And &HC0&) <> &H80&) Then
        Code = &HFFFD&
        Exit For
      End If
      Code = ((Code * 64) Or (Follow And &H3F&))
      Position = (Position + 1)
    Next Index
    If (More > 0) And (Code <> &HFFFD&) Then
      If ((Code < Least) Or (Code > &H10FFFF) Or ((Code >= &HD800&) And (Code <= &HDFFF&))) Then Code = &HFFFD&
    End If
    If (Code >= &H10000) Then
      Code = (Code - &H10000)
      Units(Used) = UnitOf(&HD800& + (Code \ 1024))
      Units(Used + 1) = UnitOf(&HDC00& + (Code And 1023))
      Used = (Used + 2)
    Else
      Units(Used) = UnitOf(Code)
      Used = (Used + 1)
    End If
  Loop
  Text = String$(Used, 0)
  Call LibcMemMove(StrPtr(Text), VarPtr(Units(0)), (Used * 2))
  TextOfUtf8 = Text
  Exit Function

Failed:
  EndForFault Err.Number, "read a text the system gave"
  EndWithMemoryLine
End Function

'Returns a UTF-16 unit (0 to &HFFFF) as the Integer that holds it.
Private Function UnitOf(ByVal Unit As Long) As Integer
  If (Unit >= &H8000&) Then UnitOf = CInt(Unit - &H10000) Else UnitOf = CInt(Unit)
End Function
