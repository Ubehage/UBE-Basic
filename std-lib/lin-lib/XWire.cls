VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XWire"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A connection of its own to the X server, over its socket and in its own language (the X Window System Protocol, version 11): it serves what the
' forms' connection, which libX11 has, does not tell, also in a program without windows. Who made it closes Fd (SysEvents.Watching).
Option Explicit

Private Declare Function socket Lib "libc.so.6" (ByVal Family As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function connect Lib "libc.so.6" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Size As Long) As Long
Private Declare Function send Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function recv Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function poll Lib "libc.so.6" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function gethostname Lib "libc.so.6" (ByVal Buffer As LongPtr, ByVal Bytes As LongPtr) As Long
Private Declare Function getaddrinfo Lib "libc.so.6" (ByVal Node As LongPtr, ByVal Service As LongPtr, ByVal Hints As LongPtr, ByVal Result As LongPtr) As Long
Private Declare Sub freeaddrinfo Lib "libc.so.6" (ByVal Result As LongPtr)

Private Const ANSWER_MS As Long = 10000             ' a server that is silent for so long is given up
Public Fd As Long
Public Root As Long                                 ' the root window of the screen
Public Screen As Long
Public HighFirst As Boolean                         ' the server has pictures with the high byte first
Private mIsOver As Boolean
Private mFirstId As Long                            ' the names this connection may give to what it makes
Private mIdStep As Long
Private mIds As Long
Private mTurn As Long                               ' the number of the last request, as the server counts: 16 bits
Private mIn() As Byte                               ' what came: from mAt to before mEnd not looked at yet
Private mAt As Long
Private mEnd As Long
Private mEvents() As Byte                           ' the events that came while an answer was waited for
Private mEvAt As Long
Private mEvEnd As Long
Private mNow() As Byte                              ' the event that NextEvent gave
Private mFailed As Long                             ' the number of the last request that failed, -1 for none

' Connects to the server of DISPLAY. False: there is none, or it does not want us.
Public Function Dial() As Boolean
    Dim s As String, i As Long, host As String, display As Long
    s = Environ$("DISPLAY")
    i = InStrRev(s, ":")
    If i = 0 Then Exit Function
    host = Left$(s, i - 1)
    s = Mid$(s, i + 1)
    display = Val(s)
    i = InStr(s, ".")
    If i > 0 Then Screen = Val(Mid$(s, i + 1))
    If InStr(host, "/") > 0 Then host = Mid$(host, InStrRev(host, "/") + 1)       ' (tcp/there:0)
    ReDim mIn(0 To 8191): ReDim mEvents(0 To 1023): ReDim mNow(0 To 31)
    mFailed = -1
    If host = "" Or host = "unix" Then
        If Not Joined(ChrW$(0) & "/tmp/.X11-unix/X" & display) Then If Not Joined("/tmp/.X11-unix/X" & display) Then Exit Function
    Else
        If Not JoinedFar(host, 6000 + display) Then Exit Function
    End If
    Dial = Greeted(display)
    If Not Dial Then CClose Fd: Fd = -1
End Function

' The server's socket in this PC; a zero before the name means one without a file.
Private Function Joined(ByVal Path As String) As Boolean
    Dim u(0 To 109) As Byte, i As Long
    u(0) = 1                                        ' AF_UNIX
    For i = 1 To Len(Path)
        u(1 + i) = AscW(Mid$(Path, i, 1))
    Next
    Fd = socket(1, &H80001, 0)                      ' SOCK_STREAM, SOCK_CLOEXEC
    If Fd < 0 Then Exit Function
    Joined = (connect(Fd, VarPtr(u(0)), 2 + Len(Path) + IIf(AscW(Path) = 0, 0, 1)) = 0)
    If Not Joined Then CClose Fd
End Function

Private Function JoinedFar(ByVal Host As String, ByVal Port As Long) As Boolean
    Dim hints(0 To 5) As LongLong, all As LongLong, p As LongLong, b As LongLong, c As LongLong, n As LongLong
    b = Utf8Of(Host, n): c = Utf8Of(CStr(Port), n)
    MemLong(VarPtr(hints(1))) = 1                   ' SOCK_STREAM
    If getaddrinfo(b, c, VarPtr(hints(0)), VarPtr(all)) = 0 Then
        p = all
        Do Until p = 0 Or JoinedFar
            ' addrinfo: family at 4, the address' size at 16, the address at 24, the next one at 40
            Fd = socket(MemLong(p + 4), &H80001, 0)
            If Fd >= 0 Then
                JoinedFar = (connect(Fd, MemLongLong(p + 24), MemLong(p + 16)) = 0)
                If Not JoinedFar Then CClose Fd
            End If
            p = MemLongLong(p + 40)
        Loop
        freeaddrinfo all
    End If
    MemFree b: MemFree c
End Function

' Says who we are, with the user's key to the server, and reads what the server has.
Private Function Greeted(ByVal Display As Long) As Boolean
    Dim key() As Byte, n As Long, b() As Byte, i As Long, p As Long, k As Long, name As String
    name = "MIT-MAGIC-COOKIE-1"
    n = KeyFor(Display, name, key)
    ReDim b(0 To 63)
    b(0) = 108: b(2) = 11                           ' the low byte first; version 11.0
    k = 12
    If n = 16 Then
        b(6) = Len(name): b(8) = n
        For i = 1 To Len(name): b(11 + i) = Asc(Mid$(name, i, 1)): Next
        For i = 0 To n - 1: b(32 + i) = key(i): Next
        k = 48
    End If
    Give VarPtr(b(0)), k
    If Not Has(8) Then Exit Function
    If mIn(0) <> 1 Then Exit Function               ' refused, or it wants to know more
    n = 8 + Word(6) * 4
    If Not Has(n) Then Exit Function
    p = 40 + ((Word(24) + 3) And Not 3) + mIn(29) * 8            ' after the maker's name and the formats: the first screen
    If Screen >= mIn(28) Then Screen = 0
    For i = 1 To Screen
        k = mIn(p + 39): p = p + 40
        Do While k > 0                              ' its depths, with 24 bytes for each visual
            p = p + 8 + Word(p + 2) * 24: k = k - 1
        Loop
    Next
    Root = MemLong(VarPtr(mIn(p)))
    mFirstId = MemLong(VarPtr(mIn(12)))
    mIdStep = MemLong(VarPtr(mIn(16))): mIdStep = mIdStep And -mIdStep      ' (its lowest bit)
    HighFirst = (mIn(30) <> 0)
    mAt = n
    Greeted = True
End Function

Private Function Word(ByVal At As Long) As Long
    Word = mIn(At) + mIn(At + 1) * 256&
End Function

' The user's key in the file of XAUTHORITY: each entry has a family (2 bytes, the high one first), then address, display, name and key, each with its
' length before it. Gives its length, 0 for none.
Private Function KeyFor(ByVal Display As Long, ByVal Name As String, Key() As Byte) As Long
    Dim path As String, f As Integer, b() As Byte, p As Long, i As Long, k As Long, family As Long, part(1 To 4) As String, best As Long, here As Long, h(0 To 255) As Byte
    Dim host As String
    path = Environ$("XAUTHORITY")
    If path = "" Then path = Environ$("HOME") & "/.Xauthority"
    On Error GoTo Done
    If FileLen(path) = 0 Then Exit Function
    If ProjectHomes Then
        f = FilesOpenNext(path, 32, 1)
    Else
        f = FreeFile
        Open path For Binary Access Read As #f
    End If
    ReDim b(0 To LOF(f) - 1)
    Get #f, , b
    Close #f
    gethostname VarPtr(h(0)), 255
    Do While h(i) <> 0: host = host & ChrW$(h(i)): i = i + 1: Loop
    Do While p + 2 <= UBound(b)
        family = b(p) * 256& + b(p + 1): p = p + 2
        For i = 1 To 4
            k = b(p) * 256& + b(p + 1): p = p + 2
            part(i) = Space$(k)
            For k = 1 To k
                Mid$(part(i), k, 1) = ChrW$(b(p)): p = p + 1
            Next
        Next
        If part(3) = Name And (part(2) = "" Or part(2) = CStr(Display)) Then
            here = IIf(family = 256 And part(1) = host, 3, IIf(family = 65535, 2, 1))     ' FamilyLocal, FamilyWild
            If here > best Then
                best = here
                KeyFor = Len(part(4))
                ReDim Key(0 To KeyFor)
                For k = 1 To KeyFor: Key(k - 1) = AscW(Mid$(part(4), k, 1)): Next
            End If
        End If
    Loop
Done:
End Function

' The server has gone.
Public Property Get IsOver() As Boolean
    IsOver = mIsOver
End Property

Private Sub Give(ByVal Address As LongLong, ByVal Bytes As LongLong)
    Dim n As LongLong
    Do While Bytes > 0 And Not mIsOver
        n = send(Fd, Address, Bytes, &H4000)        ' MSG_NOSIGNAL
        If n <= 0 Then mIsOver = True
        Address = Address + n: Bytes = Bytes - n
    Loop
End Sub

' The bytes that are here already, or that come within Milliseconds. False: nothing.
Private Function Fetch(ByVal Milliseconds As Long) As Boolean
    Dim n As LongLong, i As Long, w As LongLong
    If mIsOver Then Exit Function
    If mAt > 0 Then
        For i = mAt To mEnd - 1: mIn(i - mAt) = mIn(i): Next
        mEnd = mEnd - mAt: mAt = 0
    End If
    If mEnd > UBound(mIn) - 1024 Then ReDim Preserve mIn(0 To UBound(mIn) * 2 + 1)
    If Milliseconds > 0 Then
        w = Fd + 4294967296^                        ' pollfd: POLLIN
        If poll(VarPtr(w), 1, Milliseconds) = 0 Then Exit Function
    End If
    n = recv(Fd, VarPtr(mIn(mEnd)), UBound(mIn) + 1 - mEnd, 64)         ' MSG_DONTWAIT
    If n = 0 Then mIsOver = True
    If n <= 0 Then Exit Function
    mEnd = mEnd + n
    Fetch = True
End Function

' So many bytes are here from mAt on, or came now.
Private Function Has(ByVal Bytes As Long) As Boolean
    Dim last As LongLong
    last = SysMilliseconds()
    Do While mEnd - mAt < Bytes
        If Not Fetch(1000) Then If mIsOver Or SysMilliseconds() - last > ANSWER_MS Then mIsOver = True: Exit Function
    Loop
    Has = True
End Function

' The size of the message at mAt, 0 when it is not all here.
Private Function SizeHere() As Long
    If mEnd - mAt < 32 Then Exit Function
    SizeHere = 32
    If mIn(mAt) = 1 Or (mIn(mAt) And 127) = 35 Then SizeHere = 32 + MemLong(VarPtr(mIn(mAt + 4))) * 4       ' an answer, GenericEvent
    If mEnd - mAt < SizeHere Then SizeHere = 0
End Function

' A name for something new.
Public Function NewId() As Long
    NewId = mFirstId Or mIds * mIdStep
    mIds = (mIds + 1) And &HFFFF&
End Function

' Sends Longs Longs of L as a request; the first one is its head, of which this sets all but the second byte (Minor). Gives its number.
Public Function Request(ByVal Major As Long, ByVal Minor As Long, L() As Long, ByVal Longs As Long) As Long
    L(0) = Major + Minor * 256 + Longs * 65536
    Give VarPtr(L(0)), Longs * 4
    mTurn = (mTurn + 1) And 65535
    Request = mTurn
End Function

' The answer to the last request: its address (MemFree it), 0 when it failed. Events that come meanwhile wait for NextEvent.
Public Function Answer() As LongLong
    Dim n As Long, last As LongLong
    last = SysMilliseconds()
    Do
        n = SizeHere()
        If n = 0 Then
            If Not Fetch(1000) Then
                If SysMilliseconds() - last > ANSWER_MS Then mIsOver = True
                If mIsOver Then Exit Function
            End If
        Else
            Select Case mIn(mAt)
            Case 0
                mFailed = Word(mAt + 2)
                mAt = mAt + n
                If mFailed = mTurn Then Exit Function
            Case 1
                If Word(mAt + 2) = mTurn Then
                    Answer = MemAlloc(n)
                    MemCopy Answer, VarPtr(mIn(mAt)), n
                    mAt = mAt + n
                    Exit Function
                End If
                mAt = mAt + n
            Case Else
                If mEvEnd + n > UBound(mEvents) Then ReDim Preserve mEvents(0 To UBound(mEvents) * 2 + n)
                MemCopy VarPtr(mEvents(mEvEnd)), VarPtr(mIn(mAt)), n
                mEvEnd = mEvEnd + n
                mAt = mAt + n
            End Select
        End If
    Loop
End Function

' The server has done all requests; did that one, which has no answer, fail?
Public Function HasFailed(ByVal Number As Long) As Boolean
    Dim l(0 To 1) As Long, p As LongLong
    mFailed = -1
    Request 43, 0, l, 1                             ' GetInputFocus: it is always answered
    p = Answer()
    If p <> 0 Then MemFree p
    HasFailed = (mFailed = Number)
End Function

' The next event, 0 for none; it stays until the next call.
Public Function NextEvent() As LongLong
    Dim n As Long, p As LongLong
    If mEvAt < mEvEnd Then
        p = VarPtr(mEvents(mEvAt)): n = 32
        If (MemByte(p) And 127) = 35 Then n = 32 + MemLong(p + 4) * 4
        Keep p, n
        mEvAt = mEvAt + n
        If mEvAt = mEvEnd Then mEvAt = 0: mEvEnd = 0
        NextEvent = VarPtr(mNow(0))
        Exit Function
    End If
    Do
        n = SizeHere()
        If n = 0 Then
            If Not Fetch(0) Then Exit Function
        ElseIf mIn(mAt) < 2 Then
            mAt = mAt + n                           ' (an error: a window that is gone)
        Else
            Keep VarPtr(mIn(mAt)), n
            mAt = mAt + n
            NextEvent = VarPtr(mNow(0))
            Exit Function
        End If
    Loop
End Function

Private Sub Keep(ByVal Address As LongLong, ByVal Bytes As Long)
    If Bytes > UBound(mNow) + 1 Then ReDim mNow(0 To Bytes - 1)
    MemCopy VarPtr(mNow(0)), Address, Bytes
End Sub
