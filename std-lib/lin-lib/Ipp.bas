Attribute VB_Name = "Ipp"
' The print server (CUPS), spoken to as RFC 8010 and 8011 say: a list of attributes in a HTTP request, and a list as the answer. The server is that of
' the user's settings (CUPS_SERVER, client.conf), else the one of this PC: its socket in the file system, else port 631.
Option Explicit

Private Declare Function socket Lib "libc.so.6" (ByVal Domain As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function CConnect Lib "libc.so.6" Alias "connect" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Size As Long) As Long
Private Declare Function setsockopt Lib "libc.so.6" (ByVal Fd As Long, ByVal Level As Long, ByVal Name As Long, ByVal Value As LongPtr, _
    ByVal Size As Long) As Long
Private Declare Function CSend Lib "libc.so.6" Alias "send" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Size As LongPtr, _
    ByVal Flags As Long) As LongPtr
Private Declare Function recv Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Size As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function getaddrinfo Lib "libc.so.6" (ByVal Node As LongPtr, ByVal Service As LongPtr, ByVal Hints As LongPtr, _
    ByVal Result As LongPtr) As Long
Private Declare Sub freeaddrinfo Lib "libc.so.6" (ByVal Result As LongPtr)
Private Declare Function geteuid Lib "libc.so.6" () As Long
Private Declare Function getpwuid_r Lib "libc.so.6" (ByVal Uid As Long, ByVal Pwd As LongPtr, ByVal Buffer As LongPtr, ByVal Size As LongPtr, _
    ByVal Result As LongPtr) As Long

Public Type IppItem               ' a value of an answer
    Name As String                ' of the attribute; those in a collection: name/member
    Group As Long                 ' each printer or job is a group of its own
    Nr As Long                    ' which of the attribute's values, from 0
    Tag As Long                   ' its kind
    At As LongLong
    Size As Long
End Type

Public Type IppReply
    Status As Long                ' below 256: done
    Data As ByteList
    Items() As IppItem
    Count As Long
End Type

Private Const CONNECT_TIME As Long = 5          ' seconds
Private Const ANSWER_TIME As Long = 30

Private mSilent As LongLong       ' until then (SysMilliseconds) a server that let the program wait is not asked again

' ---------------------------------------------------------------- the request

Public Sub IppStart(B As ByteList, ByVal Operation As Long)
    B.Count = 0
    BytesTwo B, 512                                        ' version 2.0
    BytesTwo B, Operation
    BytesFour B, 1
    BytesOne B, 1                                          ' the operation's attributes
    IppText B, &H47, "attributes-charset", "utf-8"
    IppText B, &H48, "attributes-natural-language", "en"
End Sub

' An attribute, or with Name "" another value of the last one. Tag: &H42 a name, &H44 a word, &H45 an address, &H49 a kind of document.
Public Sub IppText(B As ByteList, ByVal Tag As Long, ByVal Name As String, ByVal Value As String)
    Dim at As LongLong, n As Long
    Head B, Tag, Name
    at = B.Count
    BytesTwo B, 0
    BytesUtf8 B, Value
    n = B.Count - at - 2
    MemByte(B.At + at) = n \ 256: MemByte(B.At + at + 1) = n And 255
End Sub

Private Sub Head(B As ByteList, ByVal Tag As Long, ByVal Name As String)
    BytesOne B, Tag
    BytesTwo B, Len(Name)
    BytesText B, Name
End Sub

' Tag: &H21 a number, &H23 one that stands for something.
Public Sub IppNumber(B As ByteList, ByVal Tag As Long, ByVal Name As String, ByVal Value As Long)
    Head B, Tag, Name
    BytesTwo B, 4
    BytesFour B, Value
End Sub

Public Sub IppDots(B As ByteList, ByVal Name As String, ByVal X As Long, ByVal Y As Long)
    Head B, &H32, Name
    BytesTwo B, 9
    BytesFour B, X
    BytesFour B, Y
    BytesOne B, 3                                          ' in an inch
End Sub

' A collection begins (Tag &H34) or ends (&H37), or its next member (&H4A), whose value then has no name.
Public Sub IppMark(B As ByteList, ByVal Tag As Long, ByVal Name As String)
    If Tag = &H4A Then
        IppText B, Tag, "", Name
    Else
        Head B, Tag, Name
        BytesTwo B, 0
    End If
End Sub

' ---------------------------------------------------------------- the server

' The name of the user, as the server knows it.
Public Function IppUser() As String
    Dim pwd(0 To 7) As LongLong, b(0 To 2047) As Byte, found As LongLong
    If getpwuid_r(geteuid(), VarPtr(pwd(0)), VarPtr(b(0)), 2048, VarPtr(found)) = 0 And found <> 0 Then IppUser = Utf16Of(pwd(0))
    If IppUser = "" Then IppUser = SysEnvironment("USER")
    If IppUser = "" Then IppUser = "anonymous"
End Function

' The rest of the first line of a small text file that begins with Word; "" when there is none.
Public Function LineOf(ByVal Path As String, ByVal Word As String) As String
    Dim all As String, lines() As String, i As Long, s As String
    all = SmallFile(Path)
    If all = "" Then Exit Function
    lines = Split(all, vbLf)
    For i = 0 To UBound(lines)
        s = Trim$(Replace(Replace(lines(i), vbTab, " "), vbCr, ""))
        If LCase$(Left$(s, Len(Word) + 1)) = LCase$(Word) & " " Then LineOf = Trim$(Mid$(s, Len(Word) + 2)): Exit Function
    Next
End Function

Public Function SmallFile(ByVal Path As String) As String
    Dim h As LongLong, device As Boolean, n As LongLong, done As LongLong, p As LongLong
    If SysFileOpen(Path, 1, 0, False, h, device) <> 0 Then Exit Function
    If Not device Then
        SysFileSize h, n
        If n > 0 And n < 1000000 Then
            p = MemAlloc(n + 1)
            SysFileRead h, 0, p, n, done
            MemByte(p + done) = 0
            SmallFile = Utf16Of(p)
            MemFree p
        End If
    End If
    SysFileClose h
End Function

' A connection, -1 when there is none. Host: its name for the request, "" for a socket in the file system.
Private Function Dial(ByRef Host As String) As Long
    Dim s As String, i As Long, t As LongLong
    Dial = -1
    s = SysEnvironment("CUPS_SERVER")
    If s = "" Then s = LineOf(SysEnvironment("HOME") & "/.cups/client.conf", "ServerName")
    If s = "" Then s = LineOf("/etc/cups/client.conf", "ServerName")
    i = InStr(s, "/version=")
    If i > 1 Then s = Left$(s, i - 1)
    t = SysMilliseconds()
    If t < mSilent Then Exit Function
    Host = ""
    If Left$(s, 1) = "/" Then
        Dial = DialFile(s)
    ElseIf s <> "" Then
        Dial = DialName(s, Host)
    Else
        Dial = DialFile("/run/cups/cups.sock")
        If Dial < 0 Then Dial = DialFile("/var/run/cups/cups.sock")
        If Dial < 0 Then Dial = DialName("localhost", Host)
    End If
    If Dial < 0 Then Silent t
End Function

' It said nothing since the time Since: the next questions do not wait for it too.
Private Sub Silent(ByVal Since As LongLong)
    If SysMilliseconds() - Since > 1000 Then mSilent = SysMilliseconds() + 30000
End Sub

Private Function DialFile(ByVal Path As String) As Long
    Dim a(0 To 13) As LongLong, p As LongLong, n As LongLong
    DialFile = -1
    p = Utf8Of(Path, n)
    If n < 108 Then
        MemInteger(VarPtr(a(0))) = 1                       ' AF_UNIX, then the path
        MemCopy VarPtr(a(0)) + 2, p, n
        DialFile = Joined(1, VarPtr(a(0)), 110)
    End If
    MemFree p
End Function

' Server: name, name:port, [address]:port.
Private Function DialName(ByVal Server As String, ByRef Host As String) As Long
    Dim name As String, port As String, i As Long, hints(0 To 5) As LongLong, all As LongLong, a As LongLong
    Dim p As LongLong, q As LongLong, n As LongLong
    DialName = -1
    Host = Server
    name = Server: port = "631"
    i = InStrRev(name, ":")
    If i > 1 Then If InStr(name, ":") = i Or Mid$(name, i - 1, 1) = "]" Then port = Mid$(name, i + 1): name = Left$(name, i - 1)
    name = Replace(Replace(name, "[", ""), "]", "")
    MemLong(VarPtr(hints(0)) + 8) = 1                      ' SOCK_STREAM
    p = Utf8Of(name, n): q = Utf8Of(port, n)
    If getaddrinfo(p, q, VarPtr(hints(0)), VarPtr(all)) = 0 Then
        a = all
        Do While a <> 0 And DialName < 0
            DialName = Joined(MemLong(a + 4), MemLongLong(a + 24), MemLong(a + 16))
            a = MemLongLong(a + 40)
        Loop
        freeaddrinfo all
    End If
    MemFree p
    MemFree q
End Function

Private Function Joined(ByVal Family As Long, ByVal Address As LongLong, ByVal Size As Long) As Long
    Joined = socket(Family, &H80001, 0)                    ' SOCK_STREAM, SOCK_CLOEXEC
    If Joined < 0 Then Exit Function
    Patience Joined, CONNECT_TIME
    If CConnect(Joined, Address, Size) <> 0 Then
        CClose Joined
        Joined = -1
        Exit Function
    End If
    Patience Joined, ANSWER_TIME
End Function

' How long the connection waits for the other side.
Private Sub Patience(ByVal Fd As Long, ByVal Seconds As Long)
    Dim t(0 To 1) As LongLong
    t(0) = Seconds
    setsockopt Fd, 1, 20, VarPtr(t(0)), 16                 ' SO_RCVTIMEO, SO_SNDTIMEO
    setsockopt Fd, 1, 21, VarPtr(t(0)), 16
End Sub

' False: the other side does not listen any more. (It may have said why.)
Private Function SendAll(ByVal Fd As Long, ByVal Address As LongLong, ByVal Count As LongLong) As Boolean
    Dim n As LongLong
    Do While Count > 0
        n = CSend(Fd, Address, Count, &H4000)              ' MSG_NOSIGNAL
        If n > 0 Then
            Address = Address + n: Count = Count - n
        ElseIf SysLastError() <> 4 Then
            Exit Function
        End If
    Loop
    SendAll = True
End Function

' Asks the server: the request B goes to Path, and after it the file's Size bytes (File -1: none). False: there is no answer.
Public Function IppAsk(B As ByteList, ByVal Path As String, ByVal File As LongLong, ByVal Size As LongLong, R As IppReply) As Boolean
    Dim fd As Long, host As String, proof As String, tries As Long, code As Long, head As ByteList, raw As ByteList, t As LongLong
    IppFree R
    BytesOne B, 3                                          ' the end of the attributes
    For tries = 1 To 2
        fd = Dial(host)
        If fd < 0 Then Exit For
        head.Count = 0
        BytesUtf8 head, "POST " & Path & " HTTP/1.1" & vbCrLf & "Host: " & IIf(host = "", "localhost", host) & vbCrLf & _
            "Content-Type: application/ipp" & vbCrLf & "Content-Length: " & B.Count + Size & vbCrLf & "Connection: close" & vbCrLf & proof & vbCrLf
        BytesCopy head, B.At, B.Count
        If SendAll(fd, head.At, head.Count) Then If File >= 0 Then SendFile fd, File, Size
        t = SysMilliseconds()
        code = Receive(fd, raw)
        CClose fd
        If code = 0 Then Silent t
        If code = 401 And proof = "" And host = "" Then
            ' the server asks who this is: the system tells it, for a socket in the file system
            If InStr(1, HeaderOf(raw, "WWW-Authenticate"), "PeerCred", vbTextCompare) = 0 Then Exit For
            proof = "Authorization: PeerCred " & IppUser() & vbCrLf
        Else
            If code = 200 Then IppAsk = Understand(raw, R)
            Exit For
        End If
    Next
    BytesFree head
    BytesFree raw
End Function

Private Sub SendFile(ByVal Fd As Long, ByVal File As LongLong, ByVal Size As LongLong)
    Dim b() As Byte, at As LongLong, n As LongLong
    ReDim b(0 To 65535)
    Do While at < Size
        n = Size - at
        If n > 65536 Then n = 65536
        If SysFileRead(File, at, VarPtr(b(0)), n, n) <> 0 Or n = 0 Then Exit Sub
        If Not SendAll(Fd, VarPtr(b(0)), n) Then Exit Sub
        at = at + n
    Loop
End Sub

' ---------------------------------------------------------------- the answer

' Reads the whole answer into Raw, a zero byte between the lines at its head and what follows; gives its number (200: here it is), 0 when there is none.
Private Function Receive(ByVal Fd As Long, Raw As ByteList) As Long
    Dim ends As LongLong, size As LongLong, n As LongLong
    Raw.Count = 0
    Do
        Do
            ends = HeadEnd(Raw)
            If ends > 0 Then Exit Do
            If Raw.Count > 100000 Then Exit Function
            If Not More(Fd, Raw) Then Exit Function
        Loop
        MemByte(Raw.At + ends - 1) = 0
        n = Val(Mid$(Utf16Of(Raw.At), 10, 3))
        If n < 100 Or n > 199 Then Exit Do
        ' (100: go on, the answer comes yet)
        Raw.Count = Raw.Count - ends
        For size = 0 To Raw.Count - 1: MemByte(Raw.At + size) = MemByte(Raw.At + ends + size): Next
    Loop
    If LCase$(HeaderOf(Raw, "Transfer-Encoding")) = "chunked" Then
        If Not Unchunk(Fd, Raw, ends) Then Exit Function
    ElseIf HeaderOf(Raw, "Content-Length") <> "" Then
        size = Val(HeaderOf(Raw, "Content-Length"))
        Do While Raw.Count < ends + size
            If Not More(Fd, Raw) Then Exit Function
        Loop
    Else
        Do While More(Fd, Raw): Loop
    End If
    Receive = n
End Function

' Where the empty line after the head ends, 0: not here yet.
Private Function HeadEnd(Raw As ByteList) As LongLong
    Dim i As LongLong
    For i = 0 To Raw.Count - 4
        If MemLong(Raw.At + i) = &HA0D0A0D Then HeadEnd = i + 4: Exit Function
    Next
End Function

Private Function More(ByVal Fd As Long, Raw As ByteList) As Boolean
    Dim n As LongLong
    BytesRoom Raw, 16384
    Do
        n = recv(Fd, Raw.At + Raw.Count, Raw.Room - Raw.Count, 0)
        If n >= 0 Then Exit Do
    Loop While SysLastError() = 4
    If n <= 0 Then Exit Function
    Raw.Count = Raw.Count + n
    More = True
End Function

' The body comes in pieces from From on, each with its size before it: they are put together.
Private Function Unchunk(ByVal Fd As Long, Raw As ByteList, ByVal From As LongLong) As Boolean
    Dim at As LongLong, out As LongLong, i As LongLong, size As LongLong, c As Long, other As Boolean
    at = From: out = From
    Do
        i = at: size = 0: other = False
        Do
            Do While i + 1 >= Raw.Count
                If Not More(Fd, Raw) Then Exit Function
            Loop
            c = MemByte(Raw.At + i)
            i = i + 1
            If c = 10 Then Exit Do
            If c = 59 Then other = True                    ' (what comes after a semicolon says something else)
            If other Then c = 0
            Select Case c
            Case 48 To 57: size = size * 16 + c - 48
            Case 65 To 70: size = size * 16 + c - 55
            Case 97 To 102: size = size * 16 + c - 87
            End Select
            If size > 100000000 Then Exit Function
        Loop
        If size = 0 Then Exit Do
        Do While i + size + 2 > Raw.Count
            If Not More(Fd, Raw) Then Exit Function
        Loop
        For c = 0 To size - 1: MemByte(Raw.At + out + c) = MemByte(Raw.At + i + c): Next
        out = out + size
        at = i + size + 2
    Loop
    Raw.Count = out
    Unchunk = True
End Function

Private Function HeaderOf(Raw As ByteList, ByVal Name As String) As String
    Dim s As String, i As Long, k As Long
    If Raw.Count = 0 Then Exit Function
    s = Utf16Of(Raw.At) & vbCr
    i = InStr(1, s, vbLf & Name & ":", vbTextCompare)
    If i = 0 Then Exit Function
    i = i + Len(Name) + 2
    k = InStr(i, s, vbCr)
    HeaderOf = Trim$(Mid$(s, i, k - i))
End Function

' The body of an answer becomes the list of its values.
Private Function Understand(Raw As ByteList, R As IppReply) As Boolean
    Dim p As LongLong, ends As LongLong, tag As Long, group As Long, name As String, n As Long, nr As Long, deep As Long
    Dim up(0 To 15) As String, prefix As String
    p = Raw.At
    Do While MemByte(p) <> 0: p = p + 1: Loop
    BytesCopy R.Data, p + 1, Raw.At + Raw.Count - p - 1
    If R.Data.Count < 9 Then Exit Function
    R.Status = Two(R.Data.At + 2)
    p = R.Data.At + 8: ends = R.Data.At + R.Data.Count
    ReDim R.Items(0 To 63)
    Do While p < ends
        tag = MemByte(p)
        p = p + 1
        If tag = 3 Then Exit Do
        If tag < 16 Then
            group = group + 1
        Else
            If p + 4 > ends Then Exit Function
            n = Two(p)
            If p + 4 + n > ends Then Exit Function
            If n > 0 Then
                name = Ascii(p + 2, n): nr = 0
            ElseIf deep = 0 Then
                nr = nr + 1
            End If
            p = p + 2 + n
            n = Two(p)
            p = p + 2
            If p + n > ends Then Exit Function
            Select Case tag
            Case &H34                                      ' a collection begins, and ends; and the name of a member
                If deep > 15 Then Exit Function
                up(deep) = name: deep = deep + 1
                prefix = name & "/"
            Case &H37
                If deep = 0 Then Exit Function
                deep = deep - 1: name = up(deep)
                If deep > 0 Then prefix = up(deep - 1) & "/"
            Case &H4A
                name = prefix & Ascii(p, n)
            Case Else
                If R.Count > UBound(R.Items) Then ReDim Preserve R.Items(0 To R.Count * 2)
                With R.Items(R.Count)
                    .Name = name: .Group = group: .Nr = nr: .Tag = tag: .At = p: .Size = n
                End With
                R.Count = R.Count + 1
            End Select
            p = p + n
        End If
    Loop
    Understand = True
End Function

Private Function Two(ByVal P As LongLong) As Long
    Two = MemByte(P) * 256& + MemByte(P + 1)
End Function

Private Function Ascii(ByVal P As LongLong, ByVal N As Long) As String
    Dim b() As Byte
    If N = 0 Then Exit Function
    ReDim b(0 To N)
    MemCopy VarPtr(b(0)), P, N
    Ascii = Utf16Of(VarPtr(b(0)))
End Function

Public Sub IppFree(R As IppReply)
    BytesFree R.Data
    R.Count = 0: R.Status = 0
    Erase R.Items
End Sub

' ---------------------------------------------------------------- values

' The place of value Nr of attribute Name, -1 when there is none.
Public Function IppFind(R As IppReply, ByVal Name As String, Optional ByVal Nr As Long = 0) As Long
    Dim i As Long
    For i = 0 To R.Count - 1
        If R.Items(i).Nr = Nr Then If R.Items(i).Name = Name Then If R.Items(i).Tag >= 32 Then IppFind = i: Exit Function
    Next
    IppFind = -1
End Function

' Value I as text, "" for one that is none.
Public Function IppWord(R As IppReply, ByVal I As Long) As String
    Dim p As LongLong, n As Long
    If I < 0 Then Exit Function
    p = R.Items(I).At: n = R.Items(I).Size
    Select Case R.Items(I).Tag
    Case &H35, &H36                                        ' (with its language before it)
        If n < 4 Then Exit Function
        n = Two(p)
        p = p + 2 + n
        n = Two(p)
        p = p + 2
        If p + n > R.Items(I).At + R.Items(I).Size Then Exit Function
    Case &H41 To &H49
    Case Else: Exit Function
    End Select
    IppWord = Ascii(p, n)
End Function

' Value I as a number, Part 1 the second one of two; Default when there is none.
Public Function IppLong(R As IppReply, ByVal I As Long, Optional ByVal Default As Long = 0, Optional ByVal Part As Long = 0) As Long
    Dim p As LongLong, v As LongLong
    IppLong = Default
    If I < 0 Then Exit Function
    p = R.Items(I).At + Part * 4
    If R.Items(I).Size = 1 And Part = 0 Then IppLong = MemByte(p): Exit Function
    If R.Items(I).Size < Part * 4 + 4 Then Exit Function
    v = Two(p) * 65536^ + Two(p + 2)
    If v > 2147483647 Then v = v - 4294967296^
    IppLong = v
End Function

' Dots in an inch, Part 0 across, 1 down.
Public Function IppDpi(R As IppReply, ByVal I As Long, ByVal Part As Long) As Long
    If I < 0 Then Exit Function
    If R.Items(I).Size <> 9 Then Exit Function
    IppDpi = IppLong(R, I, 0, Part)
    If MemByte(R.Items(I).At + 8) = 4 Then IppDpi = Int(IppDpi * 2.54 + 0.5)       ' (in a centimeter)
End Function

' Name has the value Word.
Public Function IppHas(R As IppReply, ByVal Name As String, ByVal Word As String) As Boolean
    Dim i As Long
    For i = 0 To R.Count - 1
        If R.Items(i).Name = Name Then If IppWord(R, i) = Word Then IppHas = True: Exit Function
    Next
End Function

' ---------------------------------------------------------------- names

' Where the server has a printer, for the request and as an address in it.
Public Function IppPath(ByVal QueueName As String) As String
    Dim p As LongLong, n As LongLong, i As LongLong, c As Long, s As String
    p = Utf8Of(QueueName, n)
    For i = 0 To n - 1
        c = MemByte(p + i)
        Select Case c
        Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126: s = s & Chr$(c)
        Case Else: s = s & "%" & Right$("0" & Hex$(c), 2)
        End Select
    Next
    MemFree p
    IppPath = "/printers/" & s
End Function

Public Function IppUri(ByVal QueueName As String) As String
    IppUri = "ipp://localhost" & IppPath(QueueName)
End Function
