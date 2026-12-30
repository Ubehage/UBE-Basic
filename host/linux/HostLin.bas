Attribute VB_Name = "Host"
' The system services of the Linux compiler (bootstrap\UBELinux.ube): the same procedures as the seed's
' Host (host\windows\HostSeed.bas), on the C library through Declares. Linux names and texts are bytes,
' read and written as UTF-8 here. A text file that is not valid UTF-8 is read as Windows-1252, the
' "ANSI code page" UBE uses on every Linux PC (vb6-lang/00-foundations.md "The ANSI code page").
Option Explicit

Private Type TimeSpec
    Sec As LongLong
    NSec As LongLong
End Type

Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buf As LongPtr, ByVal Count As LongLong) As LongLong
Private Declare Function CWrite Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buf As LongPtr, ByVal Count As LongLong) As LongLong
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function CMkdir Lib "libc.so.6" Alias "mkdir" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function CRmdir Lib "libc.so.6" Alias "rmdir" (ByVal Path As LongPtr) As Long
Private Declare Function CUnlink Lib "libc.so.6" Alias "unlink" (ByVal Path As LongPtr) As Long
Private Declare Function COpendir Lib "libc.so.6" Alias "opendir" (ByVal Path As LongPtr) As LongPtr
Private Declare Function CReaddir Lib "libc.so.6" Alias "readdir" (ByVal Dir As LongPtr) As LongPtr
Private Declare Function CClosedir Lib "libc.so.6" Alias "closedir" (ByVal Dir As LongPtr) As Long
Private Declare Function CStat Lib "libc.so.6" Alias "stat" (ByVal Path As LongPtr, ByVal Buf As LongPtr) As Long
Private Declare Function CGetenv Lib "libc.so.6" Alias "getenv" (ByVal Name As LongPtr) As LongPtr
Private Declare Function CGetpid Lib "libc.so.6" Alias "getpid" () As Long
Private Declare Function CClockGettime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, Ts As TimeSpec) As Long
Private Declare Function CReadlink Lib "libc.so.6" Alias "readlink" (ByVal Path As LongPtr, ByVal Buf As LongPtr, ByVal Size As LongLong) As LongLong
Private Declare Function CSystem Lib "libc.so.6" Alias "system" (ByVal Command As LongPtr) As Long
Private Declare Sub CExit Lib "libc.so.6" Alias "exit" (ByVal Status As Long)
Private Declare Function CMemcpy Lib "libc.so.6" Alias "memcpy" (ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Count As LongLong) As LongPtr
Private Declare Function CSchedGetaffinity Lib "libc.so.6" Alias "sched_getaffinity" (ByVal Pid As Long, ByVal Size As LongLong, ByVal Mask As LongPtr) As Long
Private Declare Function CStrlen Lib "libc.so.6" Alias "strlen" (ByVal S As LongPtr) As LongLong

Private Const O_RDONLY As Long = 0
Private Const O_WRITE_NEW As Long = 577          ' O_WRONLY Or O_CREAT Or O_TRUNC
Private Const MODE_FILE As Long = 420            ' rw-r--r--
Private Const MODE_FOLDER As Long = 493          ' rwxr-xr-x
Private Const S_IFMT As Long = &HF000&
Private Const S_IFDIR As Long = &H4000&
Private Const CLOCK_MONOTONIC As Long = 1

' Writes one line to standard output (UTF-8).
Public Sub WriteLine(ByVal Text As String)
    Console.Show
    Console.WriteLine Text
End Sub

' The command line after the program's name (made again from argv, 00-foundations.md "Command$").
Public Function CommandText() As String
    CommandText = Command$
End Function

' The folder the compiler runs from, without a trailing "/".
Public Function ExeFolder() As String
    Dim b() As Byte, n As LongLong, s As String, p As Long, link() As Byte
    ReDim b(0 To 4095)
    Utf8Z "/proc/self/exe", link
    n = CReadlink(VarPtr(link(0)), VarPtr(b(0)), 4096)
    If n <= 0 Or n >= 4096 Then Exit Function
    s = FromUtf8(b, 0, n)
    p = InStrRev(s, "/")
    If p > 1 Then
        ExeFolder = Left$(s, p - 1)
    ElseIf p = 1 Then
        ExeFolder = "/"
    End If
End Function

' How many processors the compiler may use: those in its affinity mask.
Public Function ProcessorCount() As Long
    Dim mask(0 To 127) As Byte, i As Long, b As Long, n As Long
    If CSchedGetaffinity(0, 128, VarPtr(mask(0))) = 0 Then
        For i = 0 To 127
            b = mask(i)
            Do While b <> 0
                n = n + (b And 1)
                b = b \ 2
            Loop
        Next
    End If
    If n < 1 Then n = 1
    ProcessorCount = n
End Function

Public Function ProcessId() As Long
    ProcessId = CGetpid()
End Function

' Milliseconds of a clock that only goes forward (for measuring times).
Public Function Milliseconds() As Long
    Dim ts As TimeSpec
    CClockGettime CLOCK_MONOTONIC, ts
    Milliseconds = (ts.Sec Mod 1000000) * 1000 + ts.NSec \ 1000000
End Function

Public Sub MakeFolder(ByVal Path As String)
    Dim p() As Byte
    If Not FolderExists(Path) Then
        Utf8Z Path, p
        If CMkdir(VarPtr(p(0)), MODE_FOLDER) <> 0 Then Err.Raise 75
    End If
End Sub

' Deletes a folder with the files in it (no subfolders). Nothing is reported if it fails.
Public Sub RemoveFolder(ByVal Path As String)
    Dim p() As Byte, d As LongPtr, e As LongPtr, n As LongLong, nb() As Byte, nm As String, f() As Byte
    Utf8Z Path, p
    d = COpendir(VarPtr(p(0)))
    If d <> 0 Then
        Do
            e = CReaddir(d)
            If e = 0 Then Exit Do
            ' struct dirent: d_name starts at byte 19
            n = CStrlen(e + 19)
            If n > 0 Then
                ReDim nb(0 To n - 1)
                CMemcpy VarPtr(nb(0)), e + 19, n
                nm = FromUtf8(nb, 0, n)
                If nm <> "." And nm <> ".." Then
                    Utf8Z Path & "/" & nm, f
                    CUnlink VarPtr(f(0))
                End If
            End If
        Loop
        CClosedir d
    End If
    CRmdir VarPtr(p(0))
End Sub

Public Function PathSeparator() As String
    PathSeparator = "/"
End Function

Public Sub EndProcess(ByVal ExitCode As Long)
    CExit ExitCode
End Sub

' The license key of the control with that CLSID, as the control itself gives it: only Windows has such.
Public Function LicenseKeyOf(ByVal Clsid As String) As String
End Function

' Count letters from a to p that nobody can foretell.
Public Function RandomLetters(ByVal Count As Long) As String
    Dim p() As Byte, b() As Byte, fd As Long, i As Long, n As LongLong
    Utf8Z "/dev/urandom", p
    fd = COpen(VarPtr(p(0)), O_RDONLY, 0)
    If fd < 0 Then Err.Raise 53
    ReDim b(0 To Count - 1)
    n = CRead(fd, VarPtr(b(0)), Count)
    fd = CClose(fd)
    If n <> Count Then Err.Raise 51
    For i = 0 To Count - 1
        RandomLetters = RandomLetters & Chr$(97 + (b(i) And 15))
    Next
End Function

' Linux has no registry.
Public Function RegistryText(ByVal Path As String) As String
End Function

Public Function RegistryKey(ByVal Path As String, ByVal Index As Long) As String
End Function

Public Function EnvVar(ByVal Name As String) As String
    Dim p() As Byte, v As LongPtr, n As LongLong, b() As Byte
    Utf8Z Name, p
    v = CGetenv(VarPtr(p(0)))
    If v = 0 Then Exit Function
    n = CStrlen(v)
    If n = 0 Then Exit Function
    ReDim b(0 To n - 1)
    CMemcpy VarPtr(b(0)), v, n
    EnvVar = FromUtf8(b, 0, n)
End Function

Public Function FileExists(ByVal Path As String) As Boolean
    Dim m As Long
    m = FileMode(Path)
    FileExists = (m <> -1) And ((m And S_IFMT) <> S_IFDIR)
End Function

Public Function FolderExists(ByVal Path As String) As Boolean
    Dim m As Long
    m = FileMode(Path)
    FolderExists = (m <> -1) And ((m And S_IFMT) = S_IFDIR)
End Function

' The st_mode of Path (struct stat: byte 24 on x86-64), or -1 when there is nothing there.
Private Function FileMode(ByVal Path As String) As Long
    Dim p() As Byte, st(0 To 35) As Long
    Utf8Z Path, p
    If CStat(VarPtr(p(0)), VarPtr(st(0))) <> 0 Then FileMode = -1 Else FileMode = st(6)
End Function

' Reads a whole source file: UTF-8 when it is valid UTF-8 (a byte-order mark is skipped), else as
' Windows-1252. A missing file is error 53, one that cannot be read 75.
Public Function ReadTextFile(ByVal Path As String) As String
    Dim b() As Byte, n As LongLong, first As LongLong
    n = ReadBytesFile(Path, b)
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then first = 3
    End If
    ReadTextFile = FromUtf8(b, first, n - first)
End Function

' The whole file Path in Bytes, and how many bytes it has.
Public Function ReadBytesFile(ByVal Path As String, ByRef b() As Byte) As Long
    Dim p() As Byte, fd As Long, cap As LongLong, n As LongLong, got As LongLong
    Utf8Z Path, p
    fd = COpen(VarPtr(p(0)), O_RDONLY, 0)
    If fd < 0 Then
        If FileExists(Path) Then Err.Raise 75 Else Err.Raise 53
    End If
    cap = 65536
    ReDim b(0 To cap - 1)
    Do
        If n = cap Then
            cap = cap * 2
            ReDim Preserve b(0 To cap - 1)
        End If
        got = CRead(fd, VarPtr(b(n)), cap - n)
        If got < 0 Then CClose fd: Err.Raise 75
        If got = 0 Then Exit Do
        n = n + got
    Loop
    CClose fd
    ReadBytesFile = n
End Function

' Writes a text file as UTF-8, replacing an existing one (error 75 if it cannot be written).
Public Sub WriteTextFile(ByVal Path As String, ByVal Text As String)
    Dim p() As Byte, fd As Long, b() As Byte, n As LongLong, done As LongLong, w As LongLong
    Utf8Z Path, p
    fd = COpen(VarPtr(p(0)), O_WRITE_NEW, MODE_FILE)
    If fd < 0 Then Err.Raise 75
    n = Utf8Z(Text, b)
    Do While done < n
        w = CWrite(fd, VarPtr(b(done)), n - done)
        If w <= 0 Then CClose fd: Err.Raise 75
        done = done + w
    Loop
    CClose fd
End Sub

' Writes the first Count bytes of Bytes as the file Path.
Public Sub WriteBytesFile(ByVal Path As String, ByRef Bytes() As Byte, ByVal Count As Long)
    Dim p() As Byte, fd As Long, done As LongLong, w As LongLong
    Utf8Z Path, p
    fd = COpen(VarPtr(p(0)), O_WRITE_NEW, MODE_FILE)
    If fd < 0 Then Err.Raise 75
    Do While done < Count
        w = CWrite(fd, VarPtr(Bytes(done)), Count - done)
        If w <= 0 Then CClose fd: Err.Raise 75
        done = done + w
    Loop
    CClose fd
End Sub

' Runs a command line through /bin/sh, waits for it, and returns its exit code. The tool writes to the
' compiler's own standard output and error. A shell that cannot be started is reported and gives -1.
Public Function RunTool(ByVal CommandLine As String) As Long
    Dim p() As Byte, st As Long
    Utf8Z CommandLine, p
    st = CSystem(VarPtr(p(0)))
    If st = -1 Then
        WriteLine "ubec: error: could not start: " & CommandLine
        RunTool = -1
    ElseIf (st And 127) <> 0 Then
        RunTool = 128 + (st And 127)        ' ended by a signal, as the shell reports it
    Else
        RunTool = (st \ 256) And 255
    End If
End Function

' A word for /bin/sh: in single quotes, a ' inside as '\''.
Public Function Quote(ByVal Path As String) As String
    Quote = "'" & Replace(Path, "'", "'\''") & "'"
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

' ---- UTF-8

' Text as UTF-8 in Bytes, with a zero byte after it; gives the length without the zero. A surrogate
' without its pair becomes U+FFFD, as Windows writes it.
Private Function Utf8Z(ByVal Text As String, ByRef Bytes() As Byte) As LongLong
    Dim i As Long, n As Long, u As Long, u2 As Long, cp As Long, o As LongLong, w() As Integer
    n = Len(Text)
    ReDim Bytes(0 To n * 3)
    If n > 0 Then
        ReDim w(0 To n - 1)
        CMemcpy VarPtr(w(0)), StrPtr(Text), n * 2
    End If
    For i = 0 To n - 1
        u = w(i) And &HFFFF&
        cp = u
        If u >= &HD800& And u <= &HDBFF& Then
            cp = &HFFFD&
            If i < n - 1 Then
                u2 = w(i + 1) And &HFFFF&
                If u2 >= &HDC00& And u2 <= &HDFFF& Then
                    cp = &H10000 + (u - &HD800&) * 1024 + (u2 - &HDC00&)
                    i = i + 1
                End If
            End If
        ElseIf u >= &HDC00& And u <= &HDFFF& Then
            cp = &HFFFD&
        End If
        If cp < &H80& Then
            Bytes(o) = cp: o = o + 1
        ElseIf cp < &H800& Then
            Bytes(o) = &HC0& Or (cp \ 64)
            Bytes(o + 1) = &H80& Or (cp And 63)
            o = o + 2
        ElseIf cp < &H10000 Then
            Bytes(o) = &HE0& Or (cp \ 4096)
            Bytes(o + 1) = &H80& Or ((cp \ 64) And 63)
            Bytes(o + 2) = &H80& Or (cp And 63)
            o = o + 3
        Else
            Bytes(o) = &HF0& Or (cp \ 262144)
            Bytes(o + 1) = &H80& Or ((cp \ 4096) And 63)
            Bytes(o + 2) = &H80& Or ((cp \ 64) And 63)
            Bytes(o + 3) = &H80& Or (cp And 63)
            o = o + 4
        End If
    Next
    Bytes(o) = 0
    Utf8Z = o
End Function

' The Count bytes from First as text: UTF-8 when they are valid UTF-8, else Windows-1252.
Private Function FromUtf8(ByRef Bytes() As Byte, ByVal First As LongLong, ByVal Count As LongLong) As String
    Dim u() As Integer, n As LongLong, i As LongLong, b As Long, cp As Long, need As Long, j As Long, c As Long
    Dim ok As Boolean, s As String
    If Count <= 0 Then Exit Function
    ReDim u(0 To Count - 1)
    ok = True
    i = First
    Do While i < First + Count
        b = Bytes(i)
        i = i + 1
        need = 0
        If b < &H80& Then
            cp = b
        ElseIf b >= &HC2& And b <= &HDF& Then
            cp = b And 31: need = 1
        ElseIf b >= &HE0& And b <= &HEF& Then
            cp = b And 15: need = 2
        ElseIf b >= &HF0& And b <= &HF4& Then
            cp = b And 7: need = 3
        Else
            ok = False: Exit Do
        End If
        For j = 1 To need
            If i >= First + Count Then ok = False: Exit For
            c = Bytes(i)
            If c < &H80& Or c > &HBF& Then ok = False: Exit For
            cp = cp * 64 + (c And 63)
            i = i + 1
        Next
        If Not ok Then Exit Do
        If need = 2 And (cp < &H800& Or (cp >= &HD800& And cp <= &HDFFF&)) Then ok = False: Exit Do
        If need = 3 And (cp < &H10000 Or cp > &H10FFFF) Then ok = False: Exit Do
        If cp >= &H10000 Then
            cp = cp - &H10000
            u(n) = Signed16(&HD800& + cp \ 1024)
            u(n + 1) = Signed16(&HDC00& + (cp And 1023))
            n = n + 2
        Else
            u(n) = Signed16(cp)
            n = n + 1
        End If
    Loop
    If Not ok Then
        n = 0
        For i = First To First + Count - 1
            u(n) = Signed16(Cp1252(Bytes(i)))
            n = n + 1
        Next
    End If
    s = Space$(n)
    CMemcpy StrPtr(s), VarPtr(u(0)), n * 2
    FromUtf8 = s
End Function

' A UTF-16 unit (0 to 65535) as the Integer that holds it.
Private Function Signed16(ByVal U As Long) As Integer
    If U >= 32768 Then Signed16 = U - 65536 Else Signed16 = U
End Function

' The character of byte B in Windows-1252 (the five bytes it leaves free stay their own code, as Windows
' reads them).
Private Function Cp1252(ByVal B As Long) As Long
    Select Case B
    Case &H80&: Cp1252 = &H20AC&
    Case &H82&: Cp1252 = &H201A&
    Case &H83&: Cp1252 = &H192&
    Case &H84&: Cp1252 = &H201E&
    Case &H85&: Cp1252 = &H2026&
    Case &H86&: Cp1252 = &H2020&
    Case &H87&: Cp1252 = &H2021&
    Case &H88&: Cp1252 = &H2C6&
    Case &H89&: Cp1252 = &H2030&
    Case &H8A&: Cp1252 = &H160&
    Case &H8B&: Cp1252 = &H2039&
    Case &H8C&: Cp1252 = &H152&
    Case &H8E&: Cp1252 = &H17D&
    Case &H91&: Cp1252 = &H2018&
    Case &H92&: Cp1252 = &H2019&
    Case &H93&: Cp1252 = &H201C&
    Case &H94&: Cp1252 = &H201D&
    Case &H95&: Cp1252 = &H2022&
    Case &H96&: Cp1252 = &H2013&
    Case &H97&: Cp1252 = &H2014&
    Case &H98&: Cp1252 = &H2DC&
    Case &H99&: Cp1252 = &H2122&
    Case &H9A&: Cp1252 = &H161&
    Case &H9B&: Cp1252 = &H203A&
    Case &H9C&: Cp1252 = &H153&
    Case &H9E&: Cp1252 = &H17E&
    Case &H9F&: Cp1252 = &H178&
    Case Else: Cp1252 = B
    End Select
End Function
