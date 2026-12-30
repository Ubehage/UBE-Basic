Attribute VB_Name = "Host"
' The system services of the 64-bit Windows compiler (bootstrap\UBE64.ube, UBE64NoConsole.ube): the same
' procedures as the seed's Host (HostSeed.bas), on the Windows API through Declares. Text files are
' read as UTF-8 when they are valid UTF-8 (a byte-order mark is skipped), else in the ANSI code page
' (vb6-lang/01-language.md "Source text encoding"), and written as UTF-8.
Option Explicit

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

Private Declare Function GetFileType Lib "kernel32" (ByVal hFile As LongPtr) As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, _
    ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, _
    ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, _
    ByVal lpCurrentDirectory As LongPtr, lpStartupInfo As STARTUPINFO, _
    lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, _
    ByVal dwMilliseconds As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, _
    lpExitCode As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function GetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, _
    ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function GetModuleFileNameW Lib "kernel32" (ByVal hModule As LongPtr, _
    ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr, _
    ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare Function RemoveDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function FindFirstFileW Lib "kernel32" (ByVal lpFileName As LongPtr, _
    ByVal lpFindFileData As LongPtr) As LongPtr
Private Declare Function FindNextFileW Lib "kernel32" (ByVal hFindFile As LongPtr, _
    ByVal lpFindFileData As LongPtr) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, _
    ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, _
    ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, _
    ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function GetFileSizeEx Lib "kernel32" (ByVal hFile As LongPtr, lpFileSize As LongLong) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, _
    ByVal cchWideChar As Long) As Long
Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, _
    ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Declare Function GetActiveProcessorCount Lib "kernel32" (ByVal GroupNumber As Integer) As Long
Private Declare Sub RtlMoveMemory Lib "kernel32" (ByVal Destination As LongPtr, ByVal Source As LongPtr, _
    ByVal Length As LongPtr)

Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, pclsid As Any) As Long
Private Declare Function CoInitializeEx Lib "ole32" (ByVal pvReserved As LongPtr, ByVal dwCoInit As Long) As Long
Private Declare Function CoGetClassObject Lib "ole32" (rclsid As Any, ByVal dwClsContext As Long, ByVal pvReserved As LongPtr, riid As Any, ppv As LongPtr) As Long
Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, _
    ByVal cActuals As Long, prgvt As Any, prgpvarg As Any, ByRef pvargResult As Variant) As Long
Private Declare Function SysStringLen Lib "oleaut32" (ByVal bstr As LongPtr) As Long
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal bstr As LongPtr)
Private Declare Function RtlGenRandom Lib "advapi32" Alias "SystemFunction036" (Buffer As Any, ByVal Length As Long) As Byte
Private Declare Function RegGetValueW Lib "advapi32" (ByVal hkey As LongPtr, ByVal lpSubKey As LongPtr, ByVal lpValue As LongPtr, _
    ByVal dwFlags As Long, ByVal pdwType As LongPtr, ByVal pvData As LongPtr, pcbData As Long) As Long
Private Declare Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, _
    ByVal samDesired As Long, phkResult As LongPtr) As Long
Private Declare Function RegEnumKeyW Lib "advapi32" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As LongPtr, ByVal cchName As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long

Private Const HKEY_CLASSES_ROOT As LongPtr = -2147483648^
Private Const KEY_READ As Long = &H20019
Private Const RRF_RT_REG_SZ As Long = 2
Private Const STD_INPUT_HANDLE As Long = -10
Private Const STD_OUTPUT_HANDLE As Long = -11
Private Const STD_ERROR_HANDLE As Long = -12
Private Const STARTF_USESTDHANDLES As Long = &H100
Private Const CREATE_NO_WINDOW As Long = &H8000000
Private Const INFINITE As Long = -1
Private Const INVALID_HANDLE As LongPtr = -1
Private Const INVALID_ATTRIBUTES As Long = -1
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = 1
Private Const CREATE_ALWAYS As Long = 2
Private Const OPEN_EXISTING As Long = 3
Private Const CP_ACP As Long = 0
Private Const CP_UTF8 As Long = 65001
Private Const MB_ERR_INVALID_CHARS As Long = 8

' Writes one line to standard output (UTF-16 to a console, UTF-8 to a pipe or file). The windowed compiler started without one
' says nothing (Console.Show would open a window).
Public Sub WriteLine(ByVal Text As String)
    If GetFileType(GetStdHandle(STD_OUTPUT_HANDLE)) = 0 Then Exit Sub
    Console.Show
    Console.WriteLine Text
End Sub

' The command line after the program's name.
Public Function CommandText() As String
    CommandText = Command$
End Function

' The folder the compiler runs from, without a trailing "\".
Public Function ExeFolder() As String
    Dim buf As String, n As Long, p As Long
    buf = Space$(32768)
    n = GetModuleFileNameW(0, StrPtr(buf), 32768)
    buf = Left$(buf, n)
    p = InStrRev(buf, "\")
    If p > 0 Then ExeFolder = Left$(buf, p - 1)
End Function

' How many processors the compiler may use (every processor group).
Public Function ProcessorCount() As Long
    ProcessorCount = GetActiveProcessorCount(-1)       ' ALL_PROCESSOR_GROUPS (&HFFFF)
    If ProcessorCount < 1 Then ProcessorCount = 1
End Function

Public Function ProcessId() As Long
    ProcessId = GetCurrentProcessId()
End Function

Public Function Milliseconds() As Long
    Milliseconds = GetTickCount()
End Function

Public Sub MakeFolder(ByVal Path As String)
    If Not FolderExists(Path) Then
        If CreateDirectoryW(StrPtr(Path), 0) = 0 Then Err.Raise 75
    End If
End Sub

' Deletes a folder with the files in it (no subfolders). Nothing is reported if it fails.
Public Sub RemoveFolder(ByVal Path As String)
    Dim h As LongPtr, fd(0 To 147) As Long, nm As String, p As Long
    h = FindFirstFileW(StrPtr(Path & "\*"), VarPtr(fd(0)))
    If h <> INVALID_HANDLE Then
        Do
            If (fd(0) And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
                ' WIN32_FIND_DATAW: cFileName (260 units) starts at byte 44
                nm = Space$(260)
                RtlMoveMemory StrPtr(nm), VarPtr(fd(11)), 520
                p = InStr(1, nm, ChrW(0))
                If p > 0 Then nm = Left$(nm, p - 1)
                DeleteFileW StrPtr(Path & "\" & nm)
            End If
        Loop While FindNextFileW(h, VarPtr(fd(0))) <> 0
        FindClose h
    End If
    RemoveDirectoryW StrPtr(Path)
End Sub

Public Function PathSeparator() As String
    PathSeparator = "\"
End Function

Public Sub EndProcess(ByVal ExitCode As Long)
    ExitProcess ExitCode
End Sub

Public Function EnvVar(ByVal Name As String) As String
    Dim buf As String, n As Long
    buf = Space$(32768)
    n = GetEnvironmentVariableW(StrPtr(Name), StrPtr(buf), 32768)
    If n > 0 And n < 32768 Then EnvVar = Left$(buf, n)
End Function

' The license key of the control with that CLSID ("{...}"), as the control itself gives it on a PC that has its license; "": it gives none.
Public Function LicenseKeyOf(ByVal Clsid As String) As String
    Dim id(0 To 1) As LongLong, face(0 To 1) As LongLong, p As LongPtr, key As LongPtr, reserved As Long, hr As Variant, vt(0 To 1) As Integer, at(0 To 1) As LongPtr
    Dim a As Variant, b As Variant
    If CLSIDFromString(StrPtr(Clsid), id(0)) < 0 Then Exit Function
    reserved = CoInitializeEx(0, 2)
    face(0) = &H101ABAB4B196B28F^: face(1) = &H71D3400AA009CB6^
    If CoGetClassObject(id(0), 1, 0, face(0), p) < 0 Then Exit Function
    a = 0&: b = CLngPtr(VarPtr(key))
    vt(0) = vbLong: vt(1) = vbLongLong
    at(0) = VarPtr(a): at(1) = VarPtr(b)
    If DispCallFunc(p, 48, 4, vbLong, 2, vt(0), at(0), hr) >= 0 Then            ' RequestLicKey
        If hr >= 0 And key <> 0 Then
            LicenseKeyOf = Space$(SysStringLen(key))
            RtlMoveMemory StrPtr(LicenseKeyOf), key, 2 * Len(LicenseKeyOf)
            SysFreeString key
        End If
    End If
    reserved = DispCallFunc(p, 16, 4, vbLong, 0, vt(0), at(0), hr)              ' Release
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
    Dim buf As String, h As LongPtr
    If RegOpenKeyExW(HKEY_CLASSES_ROOT, StrPtr(Path), 0, KEY_READ, h) <> 0 Then Exit Function
    buf = Space$(256)
    If RegEnumKeyW(h, Index, StrPtr(buf), 256) = 0 Then RegistryKey = Left$(buf, InStr(buf, vbNullChar) - 1)
    RegCloseKey h
End Function

Public Function FileExists(ByVal Path As String) As Boolean
    Dim a As Long
    a = GetFileAttributesW(StrPtr(Path))
    FileExists = (a <> INVALID_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_DIRECTORY) = 0)
End Function

Public Function FolderExists(ByVal Path As String) As Boolean
    Dim a As Long
    a = GetFileAttributesW(StrPtr(Path))
    FolderExists = (a <> INVALID_ATTRIBUTES) And ((a And FILE_ATTRIBUTE_DIRECTORY) <> 0)
End Function

' Reads a whole source file: UTF-8 when it is valid UTF-8 (a byte-order mark is skipped), else in the
' ANSI code page, as VB6 saves its files. A missing file is error 53, one that cannot be read 75.
Public Function ReadTextFile(ByVal Path As String) As String
    Dim h As LongPtr, size As LongLong, b() As Byte, got As Long, n As Long, first As Long, units As Long
    Dim s As String
    h = CreateFileW(StrPtr(Path), GENERIC_READ, FILE_SHARE_READ, 0, OPEN_EXISTING, 0, 0)
    If h = INVALID_HANDLE Then
        If FileExists(Path) Then Err.Raise 75 Else Err.Raise 53
    End If
    If GetFileSizeEx(h, size) = 0 Or size > 1073741823 Then CloseHandle h: Err.Raise 75
    n = size
    If n = 0 Then CloseHandle h: Exit Function
    ReDim b(0 To n - 1)
    If ReadFile(h, VarPtr(b(0)), n, got, 0) = 0 Or got <> n Then CloseHandle h: Err.Raise 75
    CloseHandle h
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then first = 3
    End If
    If first = n Then Exit Function
    units = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(b(first)), n - first, 0, 0)
    If units > 0 Then
        s = Space$(units)
        MultiByteToWideChar CP_UTF8, 0, VarPtr(b(first)), n - first, StrPtr(s), units
    Else
        ' not UTF-8: the ANSI code page, without the byte order mark (as Linux reads it)
        units = MultiByteToWideChar(CP_ACP, 0, VarPtr(b(first)), n - first, 0, 0)
        s = Space$(units)
        MultiByteToWideChar CP_ACP, 0, VarPtr(b(first)), n - first, StrPtr(s), units
    End If
    ReadTextFile = s
End Function

' The whole file Path in Bytes, and how many bytes it has.
Public Function ReadBytesFile(ByVal Path As String, ByRef Bytes() As Byte) As Long
    Dim h As LongPtr, size As LongLong, got As Long, n As Long
    h = CreateFileW(StrPtr(Path), GENERIC_READ, FILE_SHARE_READ, 0, OPEN_EXISTING, 0, 0)
    If h = INVALID_HANDLE Then Err.Raise 75
    If GetFileSizeEx(h, size) = 0 Or size > 1073741823 Then CloseHandle h: Err.Raise 75
    n = size
    ReDim Bytes(0 To n)
    If n > 0 Then
        If ReadFile(h, VarPtr(Bytes(0)), n, got, 0) = 0 Or got <> n Then CloseHandle h: Err.Raise 75
    End If
    CloseHandle h
    ReadBytesFile = n
End Function

' Writes a text file as UTF-8, replacing an existing one (error 75 if it cannot be written).
Public Sub WriteTextFile(ByVal Path As String, ByVal Text As String)
    Dim h As LongPtr, b() As Byte, n As Long, done As Long
    h = CreateFileW(StrPtr(Path), GENERIC_WRITE, 0, 0, CREATE_ALWAYS, 0, 0)
    If h = INVALID_HANDLE Then Err.Raise 75
    If Len(Text) > 0 Then
        n = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Text), Len(Text), 0, 0, 0, 0)
        ReDim b(0 To n - 1)
        WideCharToMultiByte CP_UTF8, 0, StrPtr(Text), Len(Text), VarPtr(b(0)), n, 0, 0
        If WriteFile(h, VarPtr(b(0)), n, done, 0) = 0 Or done <> n Then CloseHandle h: Err.Raise 75
    End If
    CloseHandle h
End Sub

' Writes the first Count bytes of Bytes as the file Path.
Public Sub WriteBytesFile(ByVal Path As String, ByRef Bytes() As Byte, ByVal Count As Long)
    Dim h As LongPtr, done As Long
    h = CreateFileW(StrPtr(Path), GENERIC_WRITE, 0, 0, CREATE_ALWAYS, 0, 0)
    If h = INVALID_HANDLE Then Err.Raise 75
    If WriteFile(h, VarPtr(Bytes(0)), Count, done, 0) = 0 Or done <> Count Then CloseHandle h: Err.Raise 75
    CloseHandle h
End Sub

' Runs a command line, waits for it, and returns its exit code. The tool writes to the compiler's own
' standard output and error. A tool that cannot be started is reported and gives -1.
Public Function RunTool(ByVal CommandLine As String) As Long
    Dim si As STARTUPINFO, pi As PROCESS_INFORMATION, cmd As String, code As Long
    si.cb = LenB(si)
    si.dwFlags = STARTF_USESTDHANDLES
    si.hStdInput = GetStdHandle(STD_INPUT_HANDLE)
    si.hStdOutput = GetStdHandle(STD_OUTPUT_HANDLE)
    si.hStdError = GetStdHandle(STD_ERROR_HANDLE)
    cmd = CommandLine & ChrW(0)      ' CreateProcessW may write into the command line
    If CreateProcessW(0, StrPtr(cmd), 0, 0, 1, CREATE_NO_WINDOW, 0, 0, si, pi) = 0 Then
        WriteLine "ubec: error: could not start: " & CommandLine & " (Windows error " & CStr(GetLastError()) & ")"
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
