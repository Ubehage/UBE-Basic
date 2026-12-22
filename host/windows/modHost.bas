Attribute VB_Name = "modHost"
'The Windows host: the only module that talks to the operating system (command line, console, files, exit).
'Another system gets its own version of this module with the same public procedures.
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
  lpSecurityDescriptor As Long
  bInheritHandle As Long
End Type

Private Type STARTUPINFO
  cb As Long
  lpReserved As Long
  lpDesktop As Long
  lpTitle As Long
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
  lpReserved2 As Long
  hStdInput As Long
  hStdOutput As Long
  hStdError As Long
End Type

Private Type PROCESS_INFORMATION
  hProcess As Long
  hThread As Long
  dwProcessId As Long
  dwThreadId As Long
End Type

Private Declare Function GetCommandLineW Lib "kernel32" () As Long
Private Declare Function CommandLineToArgvW Lib "shell32" (ByVal lpCmdLine As Long, ByRef pNumArgs As Long) As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As Long, ByRef lpMode As Long) As Long
Private Declare Function WriteConsoleW Lib "kernel32" (ByVal hConsoleOutput As Long, ByVal lpBuffer As Long, ByVal nNumberOfCharsToWrite As Long, ByRef lpNumberOfCharsWritten As Long, ByVal lpReserved As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function GetFileSize Lib "kernel32" (ByVal hFile As Long, ByRef lpFileSizeHigh As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As Long) As Long
Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal dwFlags As Long) As Long
Private Declare Function FormatMessageW Lib "kernel32" (ByVal dwFlags As Long, ByVal lpSource As Long, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As Long, ByVal nSize As Long, ByVal Arguments As Long) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As Long, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function GetTempPathW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As Long) As Long
Private Declare Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As Long, ByVal lpSecurityAttributes As Long) As Long
Private Declare Function RemoveDirectoryW Lib "kernel32" (ByVal lpPathName As Long) As Long
Private Declare Function GetEnvironmentVariableW Lib "kernel32" (ByVal lpName As Long, ByVal lpBuffer As Long, ByVal nSize As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function CreatePipe Lib "kernel32" (ByRef phReadPipe As Long, ByRef phWritePipe As Long, ByRef lpPipeAttributes As SECURITY_ATTRIBUTES, ByVal nSize As Long) As Long
Private Declare Function SetHandleInformation Lib "kernel32" (ByVal hObject As Long, ByVal dwMask As Long, ByVal dwFlags As Long) As Long
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As Long, ByVal lpCommandLine As Long, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, ByRef lpStartupInfo As STARTUPINFO, ByRef lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, ByRef lpExitCode As Long) As Long
Private Declare Function GetModuleFileNameW Lib "kernel32" (ByVal hModule As Long, ByVal lpFilename As Long, ByVal nSize As Long) As Long
Private Declare Function GetCurrentDirectoryW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Private Declare Function FindFirstFileW Lib "kernel32" (ByVal lpFileName As Long, ByVal lpFindFileData As Long) As Long
Private Declare Function FindNextFileW Lib "kernel32" (ByVal hFindFile As Long, ByVal lpFindFileData As Long) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long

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
'WIN32_FIND_DATAW: its size, and where the file's name starts in it (the attributes are at 0).
Private Const FIND_DATA_BYTES As Long = 592
Private Const FIND_NAME_OFFSET As Long = 44


'Fills Arguments (from 0) with the command-line arguments after the program's name; returns their number.
Public Function HostGetArguments(Arguments() As String) As Long
  Dim ArgumentList As Long
  Dim Count As Long
  Dim Index As Long
  Dim Pointer As Long
  Dim Length As Long

  ArgumentList = CommandLineToArgvW(GetCommandLineW(), Count)
  If ((ArgumentList = 0) Or (Count < 2)) Then
    If (ArgumentList <> 0) Then Call LocalFree(ArgumentList)
    HostGetArguments = 0
    Exit Function
  End If
  ReDim Arguments(0 To (Count - 2)) As String
  For Index = 1 To (Count - 1)
    Call CopyMemory(VarPtr(Pointer), (ArgumentList + (Index * 4&)), 4&)
    Length = lstrlenW(Pointer)
    Arguments(Index - 1) = String$(Length, 0)
    If (Length > 0) Then Call CopyMemory(StrPtr(Arguments(Index - 1)), Pointer, (Length * 2&))
  Next Index
  Call LocalFree(ArgumentList)
  HostGetArguments = (Count - 1)
End Function

'Writes one line to standard output.
Public Sub HostWriteOutput(ByVal Text As String)
  WriteLine GetStdHandle(STD_OUTPUT_HANDLE), Text
End Sub

'Writes one line to standard error, where all messages go.
Public Sub HostWriteError(ByVal Text As String)
  WriteLine GetStdHandle(STD_ERROR_HANDLE), Text
End Sub

'Writes text and a line end to a console (as UTF-16) or to a file or pipe (as UTF-8). Writes nothing without a handle.
Private Sub WriteLine(ByVal Handle As Long, ByVal Text As String)
  Dim Mode As Long
  Dim Written As Long
  Dim Bytes() As Byte
  Dim Count As Long

  If ((Handle = 0) Or (Handle = INVALID_HANDLE_VALUE)) Then Exit Sub
  Text = Text & vbCrLf
  If (GetConsoleMode(Handle, Mode) <> 0) Then
    Call WriteConsoleW(Handle, StrPtr(Text), Len(Text), Written, 0&)
  Else
    Count = EncodeUtf8(Text, Bytes)
    If (Count > 0) Then Call WriteFile(Handle, VarPtr(Bytes(0)), Count, Written, 0&)
  End If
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
  Dim Handle As Long
  Dim SizeLow As Long
  Dim SizeHigh As Long
  Dim ErrorCode As Long

  Handle = CreateFileW(StrPtr(Path), GENERIC_READ, (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0&, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0&)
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
'before is removed again. Returns 0 or the system's error code.
Public Function HostCheckWritable(ByVal Path As String) As Long
  Dim Handle As Long
  Dim Existed As Boolean

  Handle = CreateFileW(StrPtr(Path), GENERIC_WRITE, FILE_SHARE_READ, 0&, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0&)
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostCheckWritable = Err.LastDllError
    Exit Function
  End If
  Existed = (Err.LastDllError = ERROR_ALREADY_EXISTS)
  Call CloseHandle(Handle)
  If (Not Existed) Then Call DeleteFileW(StrPtr(Path))
  HostCheckWritable = NO_ERROR
End Function

'Returns the system's text for an error code, or the code itself when the system has no text for it.
Public Function HostErrorText(ByVal ErrorCode As Long) As String
  Dim Buffer As String
  Dim Length As Long

  Buffer = String$(1024, 0)
  Length = FormatMessageW((FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS), 0&, ErrorCode, 0&, StrPtr(Buffer), Len(Buffer), 0&)
  Buffer = Left$(Buffer, Length)
  Do While (Len(Buffer) > 0)
    If ((Right$(Buffer, 1) <> vbCr) And (Right$(Buffer, 1) <> vbLf) And (Right$(Buffer, 1) <> " ")) Then Exit Do
    Buffer = Left$(Buffer, (Len(Buffer) - 1))
  Loop
  If (Len(Buffer) = 0) Then Buffer = "system error " & CStr(ErrorCode) & "."
  HostErrorText = Buffer
End Function

'Reads a whole file into Bytes (from 0) and sets Count. Returns 0 or the system's error code.
Public Function HostReadFile(ByVal Path As String, Bytes() As Byte, ByRef Count As Long) As Long
  Dim Handle As Long
  Dim SizeLow As Long
  Dim SizeHigh As Long
  Dim Done As Long
  Dim Chunk As Long
  Dim ErrorCode As Long

  Count = 0
  Handle = CreateFileW(StrPtr(Path), GENERIC_READ, (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0&, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0&)
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostReadFile = Err.LastDllError
    Exit Function
  End If
  SizeLow = GetFileSize(Handle, SizeHigh)
  If ((SizeLow = INVALID_HANDLE_VALUE) And (Err.LastDllError <> NO_ERROR)) Then
    ErrorCode = Err.LastDllError
  ElseIf ((SizeHigh <> 0) Or (SizeLow < 0) Or (SizeLow > &H40000000)) Then
    ErrorCode = ERROR_FILE_TOO_LARGE   'over 1 GB: more than the 32-bit seed can hold
  ElseIf (SizeLow > 0) Then
    ReDim Bytes(0 To (SizeLow - 1)) As Byte
    Do While (Count < SizeLow)
      Chunk = (SizeLow - Count)
      If (Chunk > READ_CHUNK) Then Chunk = READ_CHUNK
      If (ReadFile(Handle, VarPtr(Bytes(Count)), Chunk, Done, 0&) = 0) Then
        ErrorCode = Err.LastDllError
        Exit Do
      End If
      If (Done = 0) Then Exit Do
      Count = (Count + Done)
    Loop
  End If
  Call CloseHandle(Handle)
  HostReadFile = ErrorCode
End Function

'Writes Count bytes to a file, replacing it. Returns 0 or the system's error code.
Public Function HostWriteFile(ByVal Path As String, Bytes() As Byte, ByVal Count As Long) As Long
  Dim Handle As Long
  Dim Done As Long
  Dim ErrorCode As Long

  Handle = CreateFileW(StrPtr(Path), GENERIC_WRITE, 0&, 0&, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0&)
  If (Handle = INVALID_HANDLE_VALUE) Then
    HostWriteFile = Err.LastDllError
    Exit Function
  End If
  If (Count > 0) Then
    If (WriteFile(Handle, VarPtr(Bytes(0)), Count, Done, 0&) = 0) Then
      ErrorCode = Err.LastDllError
    ElseIf (Done <> Count) Then
      ErrorCode = ERROR_FILE_TOO_LARGE
    End If
  End If
  Call CloseHandle(Handle)
  HostWriteFile = ErrorCode
End Function

'Writes text to a file as UTF-8, replacing it. Returns 0 or the system's error code. Windows converts the text (a lone
'surrogate becomes U+FFFD, as in EncodeUtf8): one character at a time took seconds for a long program's IR.
Public Function HostWriteTextFile(ByVal Path As String, ByVal Text As String) As Long
  Dim Bytes() As Byte
  Dim Count As Long

  If (Len(Text) > 0) Then
    Count = WideCharToMultiByte(CP_UTF8, 0&, StrPtr(Text), Len(Text), 0&, 0&, 0&, 0&)
    If (Count > 0) Then
      ReDim Bytes(0 To (Count - 1)) As Byte
      Count = WideCharToMultiByte(CP_UTF8, 0&, StrPtr(Text), Len(Text), VarPtr(Bytes(0)), Count, 0&, 0&)
    End If
  End If
  HostWriteTextFile = HostWriteFile(Path, Bytes, Count)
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
  Dim Handle As Long
  Dim Index As Long
  Dim Size As Long
  Dim Done As Long
  Dim ErrorCode As Long

  If Append Then
    Handle = CreateFileW(StrPtr(Path), FILE_APPEND_DATA, 0&, 0&, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0&)
  Else
    Handle = CreateFileW(StrPtr(Path), GENERIC_WRITE, 0&, 0&, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0&)
  End If
  If (Handle = INVALID_HANDLE_VALUE) Then
    WriteTextParts = Err.LastDllError
    Exit Function
  End If
  On Error GoTo Failed
  For Index = LBound(Parts) To UBound(Parts)
    If (Len(Parts(Index)) > 0) Then
      Size = WideCharToMultiByte(CP_UTF8, 0&, StrPtr(Parts(Index)), Len(Parts(Index)), 0&, 0&, 0&, 0&)
      If (Size <= 0) Then
        ErrorCode = Err.LastDllError
        Exit For
      End If
      ReDim Bytes(0 To (Size - 1)) As Byte
      Size = WideCharToMultiByte(CP_UTF8, 0&, StrPtr(Parts(Index)), Len(Parts(Index)), VarPtr(Bytes(0)), Size, 0&, 0&)
      If (Size <= 0) Then
        ErrorCode = Err.LastDllError
        Exit For
      End If
      If (WriteFile(Handle, VarPtr(Bytes(0)), Size, Done, 0&) = 0) Then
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
  'which WriteBuildFile reports (an error goes up one level only in the self-built compiler, so it is not raised).
  ErrorCode = Err.Number
  Call CloseHandle(Handle)
  WriteTextParts = -ErrorCode
End Function

'Converts bytes in the machine's code page into text.
Public Function HostCodePageToText(Bytes() As Byte, ByVal Count As Long) As String
  Dim Length As Long
  Dim Text As String

  If (Count = 0) Then Exit Function
  Length = MultiByteToWideChar(CP_ACP, 0&, VarPtr(Bytes(0)), Count, 0&, 0&)
  If (Length <= 0) Then Exit Function
  Text = String$(Length, 0)
  Length = MultiByteToWideChar(CP_ACP, 0&, VarPtr(Bytes(0)), Count, StrPtr(Text), Length)
  HostCodePageToText = Left$(Text, Length)
End Function

'Deletes a file; a file that does not exist is no error.
Public Sub HostDeleteFile(ByVal Path As String)
  Call DeleteFileW(StrPtr(Path))
End Sub

'Moves a file to Target, replacing a file there, also onto another drive (it is copied then). Returns 0 or the
'system's error code; Target is untouched when it fails.
Public Function HostMoveFile(ByVal Source As String, ByVal Target As String) As Long
  If (MoveFileExW(StrPtr(Source), StrPtr(Target), (MOVEFILE_REPLACE_EXISTING Or MOVEFILE_COPY_ALLOWED)) = 0) Then HostMoveFile = Err.LastDllError
End Function

'Creates a new, empty folder for temporary files and returns its path with \ at the end ("" when it fails).
Public Function HostNewTempFolder() As String
  Dim Buffer As String
  Dim Length As Long
  Dim Path As String
  Dim Attempt As Long

  Buffer = String$(1024, 0)
  Length = GetTempPathW(Len(Buffer), StrPtr(Buffer))
  If ((Length <= 0) Or (Length > Len(Buffer))) Then Exit Function
  Buffer = Left$(Buffer, Length)
  RemoveLeftFolders Buffer
  For Attempt = 1 To 100
    Path = Buffer & "ube-" & CStr(GetCurrentProcessId()) & "-" & Hex$(GetTickCount()) & "-" & CStr(Attempt)
    If (CreateDirectoryW(StrPtr(Path), 0&) <> 0) Then
      HostNewTempFolder = Path & "\"
      Exit Function
    End If
  Next Attempt
End Function

'Removes the work folders that stopped compilers left in Temp (the temporary folder, ending in \): a compiler
'that is stopped, by the user or a time limit, cannot remove its own. Only folders named as HostNewTempFolder
'names them, ube-<process>-<hex>-<n>, whose process has ended, and only when they hold files alone.
Private Sub RemoveLeftFolders(ByVal Temp As String)
  Dim Data() As Byte
  Dim Search As Long
  Dim Found As String
  Dim Pattern As String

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

  Length = lstrlenW(VarPtr(Data(FIND_NAME_OFFSET)))
  If (Length <= 0) Then Exit Function
  Text = String$(Length, 0)
  Call CopyMemory(StrPtr(Text), VarPtr(Data(FIND_NAME_OFFSET)), (Length * 2&))
  FoundName = Text
End Function

'Tells whether Found is the name of a compiler's work folder (ube-<process>-<hex>-<n>, as HostNewTempFolder
'makes it) whose process has ended.
Private Function IsLeftFolder(ByVal Found As String) As Boolean
  Dim Position As Long
  Dim Process As Long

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
End Function

'Moves Position past the digits (hexadecimal ones too when IsHex) of Text that start there; tells whether there
'were 1 to Most of them.
Private Function SkipDigits(ByVal Text As String, ByRef Position As Long, ByVal IsHex As Boolean, ByVal Most As Long) As Boolean
  Dim Start As Long
  Dim Code As Long

  Start = Position
  Do While (Position <= Len(Text))
    Code = Asc(Mid$(Text, Position, 1))
    If Not (((Code >= 48) And (Code <= 57)) Or (IsHex And (Code >= 65) And (Code <= 70))) Then Exit Do
    Position = (Position + 1)
  Loop
  SkipDigits = ((Position > Start) And ((Position - Start) <= Most))
End Function

'Tells whether the process with the number Process is running. One Windows cannot open for lack of rights
'counts as running; only a number no process has, or a process that has ended, is not.
Private Function IsProcessRunning(ByVal Process As Long) As Boolean
  Dim Handle As Long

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
  Dim Search As Long
  Dim Found As String
  Dim Pass As Long
  Dim Pattern As String
  Dim File As String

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
End Sub

'Removes an empty folder.
Public Sub HostRemoveFolder(ByVal Path As String)
  Call RemoveDirectoryW(StrPtr(Path))
End Sub

'Returns the value of an environment variable ("" when it is not set).
Public Function HostEnvironment(ByVal Name As String) As String
  Dim Buffer As String
  Dim Length As Long

  Buffer = String$(1024, 0)
  Length = GetEnvironmentVariableW(StrPtr(Name), StrPtr(Buffer), Len(Buffer))
  If ((Length > 0) And (Length < Len(Buffer))) Then HostEnvironment = Left$(Buffer, Length)
End Function

'Runs a program hidden, waits for it and collects what it writes to standard output and error. Sets
'ExitCode and Output. Returns 0, or the system's error code when the program could not be started.
Public Function HostRunProgram(ByVal ProgramPath As String, ByVal Arguments As String, ByRef ExitCode As Long, ByRef Output As String) As Long
  Dim Security As SECURITY_ATTRIBUTES
  Dim Startup As STARTUPINFO
  Dim Process As PROCESS_INFORMATION
  Dim ReadEnd As Long
  Dim WriteEnd As Long
  Dim CommandLine As String
  Dim Bytes() As Byte
  Dim Count As Long
  Dim Done As Long
  Dim ErrorCode As Long

  Output = ""
  ExitCode = -1
  Security.nLength = Len(Security)
  Security.bInheritHandle = 1
  If (CreatePipe(ReadEnd, WriteEnd, Security, 0&) = 0) Then
    HostRunProgram = Err.LastDllError
    Exit Function
  End If
  Call SetHandleInformation(ReadEnd, HANDLE_FLAG_INHERIT, 0&)

  Startup.cb = Len(Startup)
  Startup.dwFlags = STARTF_USESTDHANDLES
  Startup.hStdInput = 0&
  Startup.hStdOutput = WriteEnd
  Startup.hStdError = WriteEnd
  CommandLine = """" & ProgramPath & """ " & Arguments & vbNullChar
  If (CreateProcessW(StrPtr(ProgramPath), StrPtr(CommandLine), 0&, 0&, 1&, CREATE_NO_WINDOW, 0&, 0&, Startup, Process) = 0) Then
    ErrorCode = Err.LastDllError
    Call CloseHandle(ReadEnd)
    Call CloseHandle(WriteEnd)
    HostRunProgram = ErrorCode
    Exit Function
  End If
  Call CloseHandle(WriteEnd)
  Call CloseHandle(Process.hThread)

  ReDim Bytes(0 To (READ_CHUNK - 1)) As Byte
  Do
    If ((Count + READ_CHUNK) > (UBound(Bytes) + 1)) Then ReDim Preserve Bytes(0 To ((UBound(Bytes) + 1) * 2& - 1)) As Byte
    If (ReadFile(ReadEnd, VarPtr(Bytes(Count)), READ_CHUNK, Done, 0&) = 0) Then Exit Do
    If (Done = 0) Then Exit Do
    Count = (Count + Done)
  Loop
  Call CloseHandle(ReadEnd)

  Call WaitForSingleObject(Process.hProcess, INFINITE)
  Call GetExitCodeProcess(Process.hProcess, ExitCode)
  Call CloseHandle(Process.hProcess)
  Output = HostCodePageToText(Bytes, Count)
  HostRunProgram = NO_ERROR
End Function

'Returns the path of the library's project file (std-lib\UBECore.vbp): in the compiler's own folder or one
'folder up (the repository's layout, with the seed in bootstrap\); in the VB6 IDE, where the program is VB6
'itself, in the current folder or one up. Returns "" when there is none, with the paths it tried, each in
'quotes, in Looked.
Public Function HostFindLibrary(ByRef Looked As String) As String
  Dim Folder As String
  Dim Length As Long

  Looked = ""
  If HostRunsInIDE() Then
    Folder = String$(PATH_BUFFER, 0)
    Length = GetCurrentDirectoryW(PATH_BUFFER, StrPtr(Folder))
    If ((Length > 0) And (Length < PATH_BUFFER)) Then Folder = Left$(Folder, Length) Else Folder = ""
    If (Len(Folder) > 0) Then
      If (Right$(Folder, 1) <> "\") Then Folder = Folder & "\"
    End If
  Else
    Folder = String$(PATH_BUFFER, 0)
    Length = GetModuleFileNameW(0&, StrPtr(Folder), PATH_BUFFER)
    If ((Length > 0) And (Length < PATH_BUFFER)) Then Folder = ParentFolder(Left$(Folder, Length)) Else Folder = ""
  End If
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

'Tells whether the compiler runs in the VB6 IDE (the IDE's own DLL is loaded) instead of as ube.exe.
Public Function HostRunsInIDE() As Boolean
  HostRunsInIDE = (GetModuleHandleW(StrPtr("vba6.dll")) <> 0)
End Function

'Ends the process with an exit code. In the VB6 IDE it returns instead: there the process is VB6 itself,
'which ExitProcess would close at once. The exit code is then lost; the caller must end right after this.
Public Sub HostExit(ByVal ExitCode As Long)
  If HostRunsInIDE() Then Exit Sub
  ExitProcess ExitCode
End Sub
