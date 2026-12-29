Attribute VB_Name = "SysWeb"
' The network for AsyncRead and Hyperlink: HTTP/1.1 (RFC 9110, 9112) over the C library's sockets, https through the system's OpenSSL. win-lib has a
' module with the same procedures. Linux has no cache that programs share.
Option Explicit

Private Declare Function socket Lib "libc.so.6" (ByVal Domain As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function CConnect Lib "libc.so.6" Alias "connect" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Size As Long) As Long
Private Declare Function setsockopt Lib "libc.so.6" (ByVal Fd As Long, ByVal Level As Long, ByVal Name As Long, ByVal Value As LongPtr, _
    ByVal Size As Long) As Long
Private Declare Function CSend Lib "libc.so.6" Alias "send" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Size As LongPtr, _
    ByVal Flags As Long) As LongPtr
Private Declare Function recv Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Size As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function shutdown Lib "libc.so.6" (ByVal Fd As Long, ByVal How As Long) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function getaddrinfo Lib "libc.so.6" (ByVal Node As LongPtr, ByVal Service As LongPtr, ByVal Hints As LongPtr, _
    ByVal Result As LongPtr) As Long
Private Declare Sub freeaddrinfo Lib "libc.so.6" (ByVal Result As LongPtr)
Private Declare Function pthread_sigmask Lib "libc.so.6" (ByVal How As Long, ByVal NewSet As LongPtr, ByVal OldSet As LongPtr) As Long
Private Declare Function mkostemp Lib "libc.so.6" (ByVal Template As LongPtr, ByVal Flags As Long) As Long

Private Declare Function TLS_client_method Lib "libssl.so.3" () As LongPtr
Private Declare Function SSL_CTX_new Lib "libssl.so.3" (ByVal Method As LongPtr) As LongPtr
Private Declare Sub SSL_CTX_free Lib "libssl.so.3" (ByVal Ctx As LongPtr)
Private Declare Function SSL_CTX_set_default_verify_paths Lib "libssl.so.3" (ByVal Ctx As LongPtr) As Long
Private Declare Sub SSL_CTX_set_verify Lib "libssl.so.3" (ByVal Ctx As LongPtr, ByVal Mode As Long, ByVal Callback As LongPtr)
Private Declare Function SSL_new Lib "libssl.so.3" (ByVal Ctx As LongPtr) As LongPtr
Private Declare Sub SSL_free Lib "libssl.so.3" (ByVal Ssl As LongPtr)
Private Declare Function SSL_set_fd Lib "libssl.so.3" (ByVal Ssl As LongPtr, ByVal Fd As Long) As Long
Private Declare Function SSL_ctrl Lib "libssl.so.3" (ByVal Ssl As LongPtr, ByVal Cmd As Long, ByVal Number As LongPtr, ByVal P As LongPtr) As LongPtr
Private Declare Function SSL_set1_host Lib "libssl.so.3" (ByVal Ssl As LongPtr, ByVal Name As LongPtr) As Long
Private Declare Function SSL_connect Lib "libssl.so.3" (ByVal Ssl As LongPtr) As Long
Private Declare Function SSL_read Lib "libssl.so.3" (ByVal Ssl As LongPtr, ByVal Buffer As LongPtr, ByVal Bytes As Long) As Long
Private Declare Function SSL_write Lib "libssl.so.3" (ByVal Ssl As LongPtr, ByVal Buffer As LongPtr, ByVal Bytes As Long) As Long
Private Declare Function SSL_shutdown Lib "libssl.so.3" (ByVal Ssl As LongPtr) As Long
Private Declare Function SSL_get_verify_result Lib "libssl.so.3" (ByVal Ssl As LongPtr) As LongPtr
Private Declare Function SSL_get_error Lib "libssl.so.3" (ByVal Ssl As LongPtr, ByVal Rc As Long) As Long

Private Const PATIENCE_TIME As Long = 60       ' seconds without a byte

Private Type Place                ' an address in its parts
    IsSecure As Boolean
    Host As String                ' without brackets
    Port As String
    Shown As String               ' for the request: host, and port when it is not the usual one
    Path As String
    Login As String               ' user:password
End Type

Private Type Link                 ' a connection
    Fd As Long
    Ctx As LongLong
    Ssl As LongLong
    Raw As ByteList               ' what came and was not used yet: from Used on
    Used As LongLong
    Ended As Boolean
End Type

' ---------------------------------------------------------------- the transfer

' Gets what Job.Target names and tells Job of every step.
Public Sub SysFetch(ByVal Job As Download)
    Dim mask(0 To 15) As LongLong, old(0 To 15) As LongLong, rc As Long, l As Link
    mask(0) = 4096                                         ' SIGPIPE: a server that hangs up is no reason to end the program
    rc = pthread_sigmask(0, VarPtr(mask(0)), VarPtr(old(0)))
    l.Fd = -1
    On Error GoTo Failed
    Fetch Job, l
    HangUp Job, l
    rc = pthread_sigmask(2, VarPtr(old(0)), 0)
    Exit Sub
Failed:
    Job.Fail Err.Number, Err.Description
    HangUp Job, l
    rc = pthread_sigmask(2, VarPtr(old(0)), 0)
End Sub

Private Sub Fetch(ByVal Job As Download, L As Link)
    Dim url As String, head As String, code As Long, turns As Long, t As String, size As LongLong
    url = Job.Target
    If (Job.Options And vbAsyncReadOfflineOperation) <> 0 Then Job.Fail &H800C0007, "There is no copy of it on this computer": Exit Sub
    For turns = 1 To 20
        head = Ask(Job, L, url)
        If head = "" Then Exit Sub
        code = Val(Mid$(head, 10, 3))
        t = HeaderOf(head, "Location")
        If t = "" Then Exit For
        Select Case code
        Case 301, 302, 303, 307, 308
        Case Else: Exit For
        End Select
        HangUp Job, L
        url = Resolved(url, t)
        Job.Tell vbAsyncStatusCodeRedirecting, url
    Next
    If code < 200 Or code > 299 Then
        t = Left$(head, InStr(head & vbCr, vbCr) - 1)
        Job.Fail IIf(code = 404 Or code = 410, &H800C0006, &H800C0007), "The server answered " & Mid$(t, 10)
        Exit Sub
    End If
    t = Trim$(Split(HeaderOf(head, "Content-Type") & ";", ";")(0))
    If t <> "" Then Job.Tell vbAsyncStatusCodeMIMETypeAvailable, t
    If LCase$(HeaderOf(head, "Transfer-Encoding")) Like "*chunked" Then
        Job.Tell vbAsyncStatusCodeBeginDownloadData, url
        Do
            t = LineIn(L)
            size = Val("&H" & Trim$(Split(t & ";", ";")(0)) & "&")
            If t = "" Or size < 0 Then Broken Job: Exit Sub
            If size = 0 Then Exit Do
            If Not TakeSome(Job, L, size, url) Then Exit Sub
            t = LineIn(L)
        Loop
    Else
        t = HeaderOf(head, "Content-Length")
        If t <> "" Then size = Val(t) Else size = -1
        If size > 0 Then Job.Size = size
        Job.Tell vbAsyncStatusCodeBeginDownloadData, url
        If code <> 204 Then If Not TakeSome(Job, L, size, url) Then Exit Sub
    End If
    Job.Tell vbAsyncStatusCodeEndDownloadData, url
End Sub

Private Sub Broken(ByVal Job As Download)
    Job.Fail &H800C0008, "The connection broke"
End Sub

' Size bytes of the content (-1: all until the connection ends) go to Job.
Private Function TakeSome(ByVal Job As Download, L As Link, ByVal Size As LongLong, ByVal Url As String) As Boolean
    Dim n As LongLong
    Do While Size <> 0
        If L.Used >= L.Raw.Count Then
            If Not More(L) Then
                If Size > 0 Or Not L.Ended Then Broken Job: Exit Function
                Exit Do
            End If
        End If
        n = L.Raw.Count - L.Used
        If Size > 0 And n > Size Then n = Size
        If Not Job.Took(L.Raw.At + L.Used, n) Then Exit Function
        L.Used = L.Used + n
        If Size > 0 Then Size = Size - n
        Job.Tell vbAsyncStatusCodeDownloadingData, Url
    Loop
    TakeSome = True
End Function

' Asks for Url; the lines of the answer up to the empty one, "" when there is none (Job has the error).
Private Function Ask(ByVal Job As Download, L As Link, ByVal Url As String) As String
    Dim p As Place, proxy As Place, door As String, words As String, b As ByteList, path As String, code As Long, ok As Boolean
    If Not Parts(Url, p) Then Job.Fail &H800C000D, "The protocol is not known": Exit Function
    door = ProxyFor(p)
    path = p.Path
    If door = "" Then
        If Not Dial(Job, L, p.Host, p.Port) Then Exit Function
    Else
        If InStr(door, "://") = 0 Then door = "http://" & door
        If Not Parts(door, proxy) Then Job.Fail &H800C0005, "The proxy is not known": Exit Function
        If Not Dial(Job, L, proxy.Host, proxy.Port) Then Exit Function
        If p.IsSecure Then
            words = IIf(InStr(p.Host, ":") > 0, "[" & p.Host & "]", p.Host) & ":" & p.Port
            BytesUtf8 b, "CONNECT " & words & " HTTP/1.1" & vbCrLf & "Host: " & words & vbCrLf & Proof("Proxy-Authorization", proxy.Login) & vbCrLf
            ok = SendAll(L, b.At, b.Count)
            BytesFree b
            If Not ok Then Broken Job: Exit Function
            code = Val(Mid$(HeadIn(L), 10, 3))
            If code < 200 Or code > 299 Then Job.Fail &H800C0004, "The proxy made no connection": Exit Function
        Else
            path = "http://" & p.Shown & path
        End If
    End If
    If p.IsSecure Then If Not Secure(Job, L, p.Host) Then Exit Function
    Job.Tell vbAsyncStatusCodeSendingRequest, ""
    words = "GET " & path & " HTTP/1.1" & vbCrLf & "Host: " & p.Shown & vbCrLf & "User-Agent: Mozilla/5.0 (compatible; UBE)" & vbCrLf & _
        "Accept: */*" & vbCrLf & "Connection: close" & vbCrLf & Proof("Authorization", p.Login)
    If door <> "" And Not p.IsSecure Then words = words & Proof("Proxy-Authorization", proxy.Login)
    If (Job.Options And (vbAsyncReadForceUpdate Or vbAsyncReadResynchronize)) <> 0 Then words = words & "Cache-Control: no-cache" & vbCrLf
    BytesUtf8 b, words & vbCrLf
    ok = SendAll(L, b.At, b.Count)
    BytesFree b
    If ok Then
        ' (1xx: the answer comes yet)
        Do
            Ask = HeadIn(L)
        Loop While Ask Like "HTTP/1.? 1##*"
    End If
    If Not Ask Like "HTTP/#*" Then Ask = "": Broken Job
End Function

Private Function Proof(ByVal Name As String, ByVal Login As String) As String
    Dim p As LongLong, n As LongLong, i As LongLong, v As Long, k As Long, t As String
    Const LETTERS As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
    If Login = "" Then Exit Function
    p = Utf8Of(Login, n)
    For i = 0 To n - 1 Step 3
        v = CLng(MemByte(p + i)) * 65536
        If i + 1 < n Then v = v + CLng(MemByte(p + i + 1)) * 256
        If i + 2 < n Then v = v + MemByte(p + i + 2)
        For k = 0 To 3
            If i + k > n Then t = t & "=" Else t = t & Mid$(LETTERS, (v \ 64 ^ (3 - k) And 63) + 1, 1)
        Next
    Next
    MemFree p
    Proof = Name & ": Basic " & t & vbCrLf
End Function

' The user's settings, as other programs of the console read them.
Private Function ProxyFor(P As Place) As String
    Dim v As Variant, t As String
    If P.IsSecure Then t = SysEnvironment("https_proxy") Else t = SysEnvironment("http_proxy")
    If t = "" And P.IsSecure Then t = SysEnvironment("HTTPS_PROXY")
    If t = "" Then t = SysEnvironment("all_proxy")
    If t = "" Then Exit Function
    For Each v In Split(SysEnvironment("no_proxy") & "," & SysEnvironment("NO_PROXY"), ",")
        v = LCase$(Trim$(v))
        If v = "*" Then Exit Function
        If Left$(v, 1) = "." Then v = Mid$(v, 2)
        If v <> "" Then If LCase$(P.Host) = v Or Right$(LCase$(P.Host), Len(v) + 1) = "." & v Then Exit Function
    Next
    ProxyFor = t
End Function

' ---------------------------------------------------------------- addresses

Private Function Parts(ByVal Url As String, P As Place) As Boolean
    Dim i As Long, t As String
    i = InStr(Url, "://")
    If i = 0 Then Exit Function
    Select Case LCase$(Left$(Url, i - 1))
    Case "http": P.Port = "80"
    Case "https": P.Port = "443": P.IsSecure = True
    Case Else: Exit Function
    End Select
    t = Mid$(Url, i + 3)
    i = InStr(t, "#")
    If i > 0 Then t = Left$(t, i - 1)
    i = 1
    Do While i <= Len(t)
        If InStr("/?", Mid$(t, i, 1)) > 0 Then Exit Do
        i = i + 1
    Loop
    P.Path = Escaped(Mid$(t, i))
    If Left$(P.Path, 1) <> "/" Then P.Path = "/" & P.Path
    t = Left$(t, i - 1)
    i = InStrRev(t, "@")
    If i > 0 Then P.Login = Unescaped(Left$(t, i - 1)): t = Mid$(t, i + 1)
    If InStr(t, vbCr) > 0 Or InStr(t, vbLf) > 0 Or InStr(t, " ") > 0 Then Exit Function
    P.Shown = t
    i = InStrRev(t, ":")
    If i > InStr(t, "]") Then
        If i < Len(t) Then P.Port = Mid$(t, i + 1)
        t = Left$(t, i - 1)
    End If
    P.Host = Replace(Replace(t, "[", ""), "]", "")
    Parts = (P.Host <> "" And Not P.Port Like "*[!0-9]*")
End Function

' What may not stand in a request as it is becomes %xx.
Private Function Escaped(ByVal Text As String) As String
    Dim p As LongLong, n As LongLong, i As LongLong, c As Long
    p = Utf8Of(Text, n)
    For i = 0 To n - 1
        c = MemByte(p + i)
        If c <= 32 Or c >= 127 Or c = 34 Or c = 60 Or c = 62 Then Escaped = Escaped & "%" & Right$("0" & Hex$(c), 2) Else Escaped = Escaped & Chr$(c)
    Next
    MemFree p
End Function

' The address To, seen from Url.
Private Function Resolved(ByVal Url As String, ByVal [To] As String) As String
    Dim i As Long, k As Long, root As String, path As String, v() As String, w() As String, n As Long
    i = InStr(Url, "://")
    If [To] Like "[A-Za-z]*://*" Then Resolved = [To]: Exit Function
    If Left$([To], 2) = "//" Then Resolved = Left$(Url, i) & [To]: Exit Function
    k = InStr(i + 3, Url & "/", "/")
    root = Left$(Url, k - 1)
    path = Split(Split(Mid$(Url, k) & "?", "?")(0) & "#", "#")(0)
    If Left$([To], 1) = "/" Then Resolved = root & [To]: Exit Function
    If Left$([To], 1) = "?" Then Resolved = root & path & [To]: Exit Function
    path = Left$(path, InStrRev(path, "/"))
    If path = "" Then path = "/"
    v = Split(path & [To], "/")
    ReDim w(0 To UBound(v))
    For i = 1 To UBound(v)
        If v(i) = ".." Then
            If n > 0 Then n = n - 1
            If i = UBound(v) Then w(n) = "": n = n + 1
        ElseIf v(i) = "." Then
            If i = UBound(v) Then w(n) = "": n = n + 1
        Else
            w(n) = v(i): n = n + 1
        End If
    Next
    Resolved = root
    For i = 0 To n - 1
        Resolved = Resolved & "/" & w(i)
    Next
End Function

Private Function HeaderOf(ByVal Head As String, ByVal Name As String) As String
    Dim i As Long
    i = InStr(1, Head, vbLf & Name & ":", vbTextCompare)
    If i = 0 Then Exit Function
    i = i + Len(Name) + 2
    HeaderOf = Trim$(Mid$(Head, i, InStr(i, Head & vbCr, vbCr) - i))
End Function

' ---------------------------------------------------------------- the connection

Private Function Dial(ByVal Job As Download, L As Link, ByVal Host As String, ByVal Port As String) As Boolean
    Dim hints(0 To 5) As LongLong, all As LongLong, a As LongLong, p As LongLong, q As LongLong, n As LongLong, rc As Long
    Job.Tell vbAsyncStatusCodeFindingResource, Host
    MemLong(VarPtr(hints(0)) + 8) = 1                      ' SOCK_STREAM
    p = Utf8Of(Host, n): q = Utf8Of(Port, n)
    rc = getaddrinfo(p, q, VarPtr(hints(0)), VarPtr(all))
    MemFree p
    MemFree q
    If rc <> 0 Then Job.Fail &H800C0005, "The server " & Host & " was not found": Exit Function
    Job.Tell vbAsyncStatusCodeConnecting, Host
    a = all
    Do While a <> 0 And Not Job.IsStopped
        L.Fd = Joining(Job, MemLong(a + 4), MemLongLong(a + 24), MemLong(a + 16))
        If L.Fd >= 0 Then Dial = True: Exit Do
        a = MemLongLong(a + 40)
    Loop
    freeaddrinfo all
    If Not Dial Then Job.Fail &H800C0004, "No connection with " & Host & " could be made"
End Function

Private Function Joining(ByVal Job As Download, ByVal Family As Long, ByVal Address As LongLong, ByVal Size As Long) As Long
    Dim t(0 To 1) As LongLong, fd As Long
    Joining = -1
    fd = socket(Family, &H80001, 0)                        ' SOCK_STREAM, SOCK_CLOEXEC
    If fd < 0 Then Exit Function
    t(0) = PATIENCE_TIME
    setsockopt fd, 1, 20, VarPtr(t(0)), 16                 ' SO_RCVTIMEO, SO_SNDTIMEO
    setsockopt fd, 1, 21, VarPtr(t(0)), 16
    If Job.Hold(fd + 1) Then
        If CConnect(fd, Address, Size) = 0 Then Joining = fd: Exit Function
    End If
    Job.Hold 0
    CClose fd
End Function

' Ends the transfer that waits at Grip, from another thread. Called twice; InLock: Download.Hold has to wait, so the connection is still this one.
Public Sub SysFetchStop(ByVal Grip As LongLong, ByVal InLock As Boolean)
    If InLock Then shutdown Grip - 1, 2
End Sub

Private Sub HangUp(ByVal Job As Download, L As Link)
    If L.Ssl <> 0 Then SSL_free L.Ssl: L.Ssl = 0
    If L.Ctx <> 0 Then SSL_CTX_free L.Ctx: L.Ctx = 0
    Job.Hold 0
    If L.Fd >= 0 Then CClose L.Fd: L.Fd = -1
    BytesFree L.Raw
    L.Used = 0
    L.Ended = False
End Sub

Private Function Secure(ByVal Job As Download, L As Link, ByVal Host As String) As Boolean
    Dim p As LongLong, n As LongLong, rc As Long, why As LongLong
    On Error GoTo Without
    L.Ctx = SSL_CTX_new(TLS_client_method())
    On Error GoTo 0
    If L.Ctx = 0 Then RaiseNumber 7
    SSL_CTX_set_default_verify_paths L.Ctx
    SSL_CTX_set_verify L.Ctx, 1, 0                         ' SSL_VERIFY_PEER
    L.Ssl = SSL_new(L.Ctx)
    If L.Ssl = 0 Then RaiseNumber 7
    p = Utf8Of(Host, n)
    If Host Like "*[A-Za-z]*" And InStr(Host, ":") = 0 Then SSL_ctrl L.Ssl, 55, 0, p                   ' SSL_CTRL_SET_TLSEXT_HOSTNAME
    SSL_set1_host L.Ssl, p
    MemFree p
    SSL_set_fd L.Ssl, L.Fd
    rc = SSL_connect(L.Ssl)
    If rc = 1 Then Secure = True: Exit Function
    why = SSL_get_verify_result(L.Ssl)
    If why <> 0 Then
        Job.Fail &H800C0019, "The certificate of the server is not valid (" & why & ")"
    Else
        Job.Fail &H800C0004, "No secure connection with " & Host & " could be made"
    End If
    Exit Function
Without:
    Job.Fail &H800C000D, "https needs OpenSSL 3 (libssl.so.3)"
End Function

Private Function SendAll(L As Link, ByVal Address As LongLong, ByVal Count As LongLong) As Boolean
    Dim n As LongLong
    If L.Ssl <> 0 Then SendAll = (SSL_write(L.Ssl, Address, Count) > 0): Exit Function
    Do While Count > 0
        n = CSend(L.Fd, Address, Count, &H4000)            ' MSG_NOSIGNAL
        If n > 0 Then
            Address = Address + n: Count = Count - n
        ElseIf SysLastError() <> 4 Then
            Exit Function
        End If
    Loop
    SendAll = True
End Function

' Reads what comes next into Raw. False: nothing does; Ended: because that was all.
Private Function More(L As Link) As Boolean
    Dim n As LongLong
    If L.Used >= L.Raw.Count Then L.Raw.Count = 0: L.Used = 0
    BytesRoom L.Raw, 65536
    If L.Ssl <> 0 Then
        n = SSL_read(L.Ssl, L.Raw.At + L.Raw.Count, 65536)
        If n <= 0 Then L.Ended = (SSL_get_error(L.Ssl, n) = 6)                                      ' SSL_ERROR_ZERO_RETURN
    Else
        Do
            n = recv(L.Fd, L.Raw.At + L.Raw.Count, 65536, 0)
            If n >= 0 Then Exit Do
        Loop While SysLastError() = 4
        L.Ended = (n = 0)
    End If
    If n <= 0 Then Exit Function
    L.Raw.Count = L.Raw.Count + n
    More = True
End Function

' The next line, without its end.
Private Function LineIn(L As Link) As String
    Dim i As LongLong, k As LongLong
    i = L.Used
    Do
        If i >= L.Raw.Count Then
            k = i - L.Used
            If k > 100000 Then Exit Function
            If Not More(L) Then Exit Function
            i = L.Used + k
        End If
        If MemByte(L.Raw.At + i) = 10 Then Exit Do
        i = i + 1
    Loop
    For k = L.Used To i - 1
        If MemByte(L.Raw.At + k) <> 13 Then LineIn = LineIn & ChrW$(MemByte(L.Raw.At + k))
    Next
    L.Used = i + 1
End Function

' The lines up to an empty one.
Private Function HeadIn(L As Link) As String
    Dim t As String
    Do
        t = LineIn(L)
        If t = "" Or Len(HeadIn) > 200000 Then Exit Do
        HeadIn = HeadIn & t & vbCrLf
    Loop
End Function

' ---------------------------------------------------------------- files and addresses for others

' A new empty file in the folder for such files, "": there is none to be had.
Public Function SysTempFile() As String
    Dim t As String, p As LongLong, n As LongLong, fd As Long
    t = SysEnvironment("TMPDIR")
    If t = "" Then t = "/tmp"
    p = Utf8Of(t & "/ubeXXXXXX", n)
    fd = mkostemp(p, &H80000)                              ' O_CLOEXEC
    If fd >= 0 Then CClose fd: SysTempFile = Utf16Of(p)
    MemFree p
End Function

' Opens a file or an address with the program that the user has for it.
Public Sub SysOpen(ByVal Target As String)
    Dim id As LongLong
    If SysShell("xdg-open """ & Replace(Target, """", "%22") & """", 1, id) <> 0 Then Err.Raise &H80070002, , "'" & Target & "' cannot be opened"
End Sub
