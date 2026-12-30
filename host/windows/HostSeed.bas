Attribute VB_Name = "Host"
' The system services of the VB6 seed (bootstrap\UBE.vbp): console output, files, environment, running a
' tool. The UBE builds of the compiler list another module named Host with the same procedures.
Option Explicit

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

Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByRef lpBuffer As Any, _
    ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, _
    ByVal lpOverlapped As Long) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, _
    ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, _
    ByVal cbMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As Long, ByRef lpMode As Long) As Long
Private Declare Function WriteConsoleW Lib "kernel32" (ByVal hConsoleOutput As Long, ByVal lpBuffer As Long, _
    ByVal nNumberOfCharsToWrite As Long, ByRef lpNumberOfCharsWritten As Long, ByVal lpReserved As Long) As Long
Private Declare Function RtlGenRandom Lib "advapi32" Alias "SystemFunction036" (Buffer As Any, ByVal Length As Long) As Byte
Private Declare Function RegGetValueW Lib "advapi32" (ByVal hkey As Long, ByVal lpSubKey As Long, ByVal lpValue As Long, _
    ByVal dwFlags As Long, ByVal pdwType As Long, ByVal pvData As Long, pcbData As Long) As Long
Private Declare Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As Long, ByVal lpSubKey As Long, ByVal ulOptions As Long, _
    ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegEnumKeyW Lib "advapi32" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As Long, ByVal cchName As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long
Private Const HKEY_CLASSES_ROOT As Long = &H80000000
Private Const KEY_READ As Long = &H20019
Private Const RRF_RT_REG_SZ As Long = 2
Private Const CP_ACP As Long = 0
Private Const CP_UTF8 As Long = 65001
Private Const MB_ERR_INVALID_CHARS As Long = 8
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As Long, _
    ByVal lpCommandLine As Long, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, _
    ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, _
    ByVal lpCurrentDirectory As Long, ByRef lpStartupInfo As STARTUPINFO, _
    ByRef lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, _
    ByVal dwMilliseconds As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, _
    ByRef lpExitCode As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function GetEnvironmentVariableW Lib "kernel32" (ByVal lpName As Long, _
    ByVal lpBuffer As Long, ByVal nSize As Long) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long

Private Const STD_OUTPUT_HANDLE As Long = -11
Private Const STARTF_USESTDHANDLES As Long = &H100
Private Const CREATE_NO_WINDOW As Long = &H8000000
Private Const INFINITE As Long = -1
Private Const STD_INPUT_HANDLE As Long = -10
Private Const STD_ERROR_HANDLE As Long = -12

' Writes one line to standard output, if the seed has one, as std-lib's Console does: to a console as
' UTF-16, to a pipe or file as UTF-8.
Public Sub WriteLine(ByVal Text As String)
    Dim h As Long, b() As Byte, written As Long, mode As Long, n As Long
    h = GetStdHandle(STD_OUTPUT_HANDLE)
    If h = 0 Or h = -1 Then Exit Sub
    Text = Text & vbCrLf
    If GetConsoleMode(h, mode) <> 0 Then
        WriteConsoleW h, StrPtr(Text), Len(Text), written, 0
    Else
        n = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Text), Len(Text), 0, 0, 0, 0)
        ReDim b(0 To n - 1)
        WideCharToMultiByte CP_UTF8, 0, StrPtr(Text), Len(Text), VarPtr(b(0)), n, 0, 0
        WriteFile h, b(0), n, written, 0
    End If
End Sub

' The command line after the program's name.
Public Function CommandText() As String
    CommandText = Command$
End Function

' The folder the compiler runs from, without a trailing "\".
Public Function ExeFolder() As String
    ExeFolder = App.Path
    If Right$(ExeFolder, 1) = "\" Then ExeFolder = Left$(ExeFolder, Len(ExeFolder) - 1)
End Function

Public Function ProcessId() As Long
    ProcessId = GetCurrentProcessId()
End Function

Public Function Milliseconds() As Long
    Milliseconds = GetTickCount()
End Function

Public Sub MakeFolder(ByVal Path As String)
    If Not FolderExists(Path) Then MkDir Path
End Sub

' Deletes a folder with the files in it (no subfolders).
Public Sub RemoveFolder(ByVal Path As String)
    Dim f As String
    On Error Resume Next
    f = Dir$(Path & "\*.*")
    Do While f <> ""
        Kill Path & "\" & f
        f = Dir$()
    Loop
    RmDir Path
    Err.Clear
End Sub

Public Function PathSeparator() As String
    PathSeparator = "\"
End Function

Public Sub EndProcess(ByVal ExitCode As Long)
    ExitProcess ExitCode
End Sub

Public Function EnvVar(ByVal Name As String) As String
    Dim buf As String, n As Long
    buf = String$(1024, vbNullChar)
    n = GetEnvironmentVariableW(StrPtr(Name), StrPtr(buf), 1024)
    If n > 0 And n < 1024 Then EnvVar = Left$(buf, n)
End Function

' (The seed only makes the compiler, which has no controls.)
Public Function LicenseKeyOf(ByVal Clsid As String) As String
End Function

' Count letters from a to p that nobody can foretell.
Public Function RandomLetters(ByVal Count As Long) As String
    Dim b() As Byte, i As Long
    ReDim b(0 To Count - 1)
    If RtlGenRandom(b(0), Count) = 0 Then Err.Raise 51
    For i = 0 To Count - 1
        RandomLetters = RandomLetters & Chr$(97 + (b(i) And 15))
    Next
End Function

' The default value of the key Path under HKEY_CLASSES_ROOT, "" when there is none.
Public Function RegistryText(ByVal Path As String) As String
    Dim buf As String, n As Long
    n = 4096
    buf = Space$(2048)
    If RegGetValueW(HKEY_CLASSES_ROOT, StrPtr(Path), 0, RRF_RT_REG_SZ, 0, StrPtr(buf), n) = 0 Then RegistryText = Left$(buf, n \ 2 - 1)
End Function

' The name of the key number Index (from 0) under the key Path there, "" after the last.
Public Function RegistryKey(ByVal Path As String, ByVal Index As Long) As String
    Dim buf As String, h As Long
    If RegOpenKeyExW(HKEY_CLASSES_ROOT, StrPtr(Path), 0, KEY_READ, h) <> 0 Then Exit Function
    buf = Space$(256)
    If RegEnumKeyW(h, Index, StrPtr(buf), 256) = 0 Then RegistryKey = Left$(buf, InStr(buf, vbNullChar) - 1)
    RegCloseKey h
End Function

Public Function FileExists(ByVal Path As String) As Boolean
    On Error Resume Next
    Dim a As Long
    a = GetAttr(Path)
    FileExists = (Err.Number = 0) And ((a And vbDirectory) = 0)
    Err.Clear
End Function

Public Function FolderExists(ByVal Path As String) As Boolean
    On Error Resume Next
    Dim a As Long
    a = GetAttr(Path)
    FolderExists = (Err.Number = 0) And ((a And vbDirectory) <> 0)
    Err.Clear
End Function

' Reads a whole source file (system ANSI code page, as VB6 source files are).
' As the UBE builds' Host: UTF-8 (a byte order mark is skipped), else the ANSI code page, as VB6 saves
' its files.
Public Function ReadTextFile(ByVal Path As String) As String
    Dim f As Integer, b() As Byte, n As Long, first As Long, units As Long, s As String
    f = FreeFile
    Open Path For Binary Access Read As #f
    n = LOF(f)
    If n > 0 Then
        ReDim b(0 To n - 1)
        Get #f, , b
    End If
    Close #f
    If n = 0 Then Exit Function
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then first = 3
    End If
    If first = n Then Exit Function
    units = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(b(first)), n - first, 0, 0)
    If units > 0 Then
        s = Space$(units)
        MultiByteToWideChar CP_UTF8, 0, VarPtr(b(first)), n - first, StrPtr(s), units
    Else
        units = MultiByteToWideChar(CP_ACP, 0, VarPtr(b(first)), n - first, 0, 0)
        s = Space$(units)
        MultiByteToWideChar CP_ACP, 0, VarPtr(b(first)), n - first, StrPtr(s), units
    End If
    ReadTextFile = s
End Function

' The whole file Path in Bytes, and how many bytes it has.
Public Function ReadBytesFile(ByVal Path As String, ByRef Bytes() As Byte) As Long
    Dim f As Integer, n As Long
    f = FreeFile
    Open Path For Binary Access Read As #f
    n = LOF(f)
    ReDim Bytes(0 To n)
    If n > 0 Then
        ReDim Bytes(0 To n - 1)
        Get #f, , Bytes
    End If
    Close #f
    ReadBytesFile = n
End Function

' Writes a text file as UTF-8, replacing an existing one (as the UBE builds' Host).
Public Sub WriteTextFile(ByVal Path As String, ByVal Text As String)
    Dim f As Integer, b() As Byte, n As Long
    If FileExists(Path) Then Kill Path
    f = FreeFile
    Open Path For Binary Access Write As #f
    If Len(Text) > 0 Then
        n = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Text), Len(Text), 0, 0, 0, 0)
        ReDim b(0 To n - 1)
        WideCharToMultiByte CP_UTF8, 0, StrPtr(Text), Len(Text), VarPtr(b(0)), n, 0, 0
        Put #f, , b
    End If
    Close #f
End Sub

' Writes the first Count bytes of Bytes as the file Path.
Public Sub WriteBytesFile(ByVal Path As String, ByRef Bytes() As Byte, ByVal Count As Long)
    Dim f As Integer, b() As Byte, i As Long
    If FileExists(Path) Then Kill Path
    ReDim b(0 To Count - 1)
    For i = 0 To Count - 1
        b(i) = Bytes(i)
    Next
    f = FreeFile
    Open Path For Binary Access Write As #f
    Put #f, , b
    Close #f
End Sub

' Runs a command line, waits for it, and returns its exit code. The tool writes to the seed's own
' standard output and error. A tool that cannot be started is reported and gives -1.
Public Function RunTool(ByVal CommandLine As String) As Long
    Dim si As STARTUPINFO, pi As PROCESS_INFORMATION, cmd As String, code As Long
    si.cb = LenB(si)
    si.dwFlags = STARTF_USESTDHANDLES
    si.hStdInput = GetStdHandle(STD_INPUT_HANDLE)
    si.hStdOutput = GetStdHandle(STD_OUTPUT_HANDLE)
    si.hStdError = GetStdHandle(STD_ERROR_HANDLE)
    cmd = CommandLine & vbNullChar
    If CreateProcessW(0, StrPtr(cmd), 0, 0, 1, CREATE_NO_WINDOW, 0, 0, si, pi) = 0 Then
        WriteLine "ubec: error: could not start: " & CommandLine & " (Windows error " & GetLastError() & ")"
        RunTool = -1
        Exit Function
    End If
    WaitForSingleObject pi.hProcess, INFINITE
    GetExitCodeProcess pi.hProcess, code
    CloseHandle pi.hThread
    CloseHandle pi.hProcess
    RunTool = code
End Function

Public Function Quote(ByVal Path As String) As String
    Quote = """" & Path & """"
End Function

Public Function BaseName(ByVal Path As String) As String
    Dim p As Long, s As String
    p = InStrRev(Path, "\")
    If InStrRev(Path, "/") > p Then p = InStrRev(Path, "/")
    s = Mid$(Path, p + 1)
    p = InStrRev(s, ".")
    If p > 1 Then s = Left$(s, p - 1)
    BaseName = s
End Function
