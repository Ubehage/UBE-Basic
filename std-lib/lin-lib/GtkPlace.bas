Attribute VB_Name = "GtkPlace"
' Where GTK's files are on Linux (win-lib/GtkPlace.bas has the same procedures): for the programs that use it (gtk-lib), and for the IDE (GtkSeen.bas).
Option Explicit

Private Declare Function dlerror Lib "libc.so.6" () As LongPtr
Private Declare Function CAccess Lib "libc.so.6" Alias "access" (ByVal path As LongPtr, ByVal mode As Long) As Long
Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal path As LongPtr, ByVal flags As Long) As Long
Private Declare Function CSeek Lib "libc.so.6" Alias "lseek" (ByVal fd As Long, ByVal offset As LongPtr, ByVal from As Long) As LongPtr
Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal fd As Long, ByVal buffer As LongPtr, ByVal count As LongPtr) As LongPtr
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal fd As Long) As Long

Public Function GtkFiles(ByRef Name As String) As String
    Select Case Name
    Case "gtk": GtkFiles = "libgtk-4.so.1"
    Case "glib": GtkFiles = "libglib-2.0.so.0"
    Case "gobject": GtkFiles = "libgobject-2.0.so.0"
    Case "gio": GtkFiles = "libgio-2.0.so.0"
    Case "x11": GtkFiles = "libX11.so.6"
    End Select
End Function

' Folder "": this program could not load File: the file that was missing, itself or one that it needs. The loader's words: "libname.so.1: cannot open ..."
' Else: File when a program would not find it. (What it needs came with it: it is a package of the system.)
Public Function MissingFile(ByRef File As String, ByRef Folder As String) As String
    Dim s As String, i As Long
    If Folder <> "" Then
        If Not IsKnown(File) Then MissingFile = File
        Exit Function
    End If
    s = TextAt(dlerror())
    i = InStr(s, ": ")
    If i > 1 And InStr(s, "No such file") > 0 Then MissingFile = Left$(s, i - 1)
End Function

' Where the loader looks: the folders of LD_LIBRARY_PATH, its own list, the system's folders.
Private Function IsKnown(ByRef File As String) As Boolean
    Dim folder As Variant
    For Each folder In Split(Environ$("LD_LIBRARY_PATH"), ":")
        If folder <> "" Then If IsThere(folder & "/" & File) Then IsKnown = True: Exit Function
    Next
    If IsListed(File) Then IsKnown = True: Exit Function
    For Each folder In Array("/lib", "/usr/lib", "/lib64", "/usr/lib64")
        If IsThere(folder & "/" & File) Then IsKnown = True: Exit Function
    Next
End Function

' The loader's list, /etc/ld.so.cache: a head of 48 bytes, then 24 bytes for each library: what it is for, the places of its name and of its path in
' this file, and what it asks of the processor.
Private Function IsListed(ByRef File As String) As Boolean
    Const X86_64 As Long = &H300
    Dim b() As Byte, p As LongLong, size As LongLong, n As Long, i As Long, e As LongLong
    size = ReadAll("/etc/ld.so.cache", b)
    If size < 48 Then Exit Function
    p = VarPtr(b(0))
    If TextAt(p, 20) <> "glibc-ld.so.cache1.1" Then Exit Function
    n = MemLong(p + 20)
    If n < 0 Or 48 + n * 24^ > size Then Exit Function
    For i = 0 To n - 1
        e = p + 48 + i * 24^
        If (MemLong(e) And &HFF00&) = X86_64 Then
            If MemLong(e + 4) > 0 And MemLong(e + 4) < size And MemLong(e + 8) > 0 And MemLong(e + 8) < size Then
                If TextAt(p + MemLong(e + 4), Len(File) + 1) = File Then
                    ' (the list may be older than the folder)
                    If IsThere(TextAt(p + MemLong(e + 8))) Then IsListed = True: Exit Function
                End If
            End If
        End If
    Next
End Function

' The bytes of a file, and a zero after them; how many there are.
Private Function ReadAll(ByRef Path As String, b() As Byte) As LongLong
    Dim s() As Byte, fd As Long, size As LongLong
    s = Utf8(Path)
    fd = COpen(VarPtr(s(0)), 0)
    If fd < 0 Then Exit Function
    size = CSeek(fd, 0, 2)
    If size > 0 And size < 100000000 Then
        ReDim b(0 To size)
        If CSeek(fd, 0, 0) = 0 Then ReadAll = CRead(fd, VarPtr(b(0)), size)
        If ReadAll < 0 Then ReadAll = 0
        b(ReadAll) = 0
    End If
    CClose fd
End Function

Private Function IsThere(ByVal Path As String) As Boolean
    Dim s() As Byte
    s = Utf8(Path)
    IsThere = CAccess(VarPtr(s(0)), 4) = 0
End Function

Private Function Utf8(ByRef Text As String) As Byte()
    Dim n As LongLong, p As LongLong, b() As Byte
    p = Utf8Of(Text, n)
    ReDim b(0 To n)
    If n > 0 Then MemCopy VarPtr(b(0)), p, n
    MemFree p
    Utf8 = b
End Function

' The text that ends with a zero, or after Most bytes. (Names of libraries are ASCII.)
Private Function TextAt(ByVal P As LongLong, Optional ByVal Most As Long = 4096) As String
    If P = 0 Then Exit Function
    Do While MemByte(P) <> 0 And Len(TextAt) < Most
        TextAt = TextAt & ChrW$(MemByte(P)): P = P + 1
    Loop
End Function
