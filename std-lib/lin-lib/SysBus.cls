VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SysBus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A connection to a D-Bus daemon over its socket: asks for methods and reads what comes, one message at a time. It never waits. Who made it
' closes Fd (SysEvents.Watching).
Option Explicit

Private Declare Function socket Lib "libc.so.6" (ByVal Family As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function connect Lib "libc.so.6" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Size As Long) As Long
Private Declare Function send Lib "libc.so.6" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function recvmsg Lib "libc.so.6" (ByVal Fd As Long, ByVal Msg As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function getuid Lib "libc.so.6" () As Long

Private Const MOST As Long = 1048576               ' more than this in one message is nothing for us
Public Fd As Long
Private mPhase As Long                              ' answers to the greeting that are still to come: 2, 1, 0; -1: it is over
Private mSerial As Long
Private mOut() As Byte                              ' what is written: before the greeting is answered nothing may be sent
Private mOutEnd As Long
Private mStart As Long                              ' where the message starts that is being written (its places count from there)
Private mIn() As Byte                               ' what came and was not taken yet
Private mInEnd As Long
Private mTaken As Long                              ' the bytes of the message that is being read
Private mAt As Long                                 ' the next place in it
Private mFds(0 To 15) As Long                       ' descriptors that came
Private mFdCount As Long

' The message that is being read
Public Kind As Long                                 ' 1 a call, 2 an answer, 3 an error, 4 a signal
Public ReplyTo As Long                              ' the number of the call that it answers
Public Path As String
Public Interface As String
Public Member As String

Private Sub Class_Terminate()
    Do While mFdCount > 0
        CClose TakeFd()
    Loop
End Sub

' Address: like unix:path=/run/dbus/system_bus_socket, several with ; between them. False: there is nobody.
Public Function Dial(ByVal Address As String) As Boolean
    Dim a As Variant, i As Long, s As String, j As Long, u(0 To 109) As Byte, b As LongLong, n As LongLong, size As Long
    ReDim mOut(0 To 1023): ReDim mIn(0 To 4095)
    For Each a In Split(Address, ";")
        i = InStr(a, "unix:path=")
        If i = 0 Then i = InStr(a, "unix:abstract=")
        If i = 1 Then
            s = Mid$(a, InStr(a, "=") + 1)
            i = InStr(s, ",")
            If i > 0 Then s = Left$(s, i - 1)
            j = IIf(InStr(a, "unix:a") = 1, 1, 0)
            b = Utf8Of(s, n)
            If n < 107 Then
                Erase u
                u(0) = 1                            ' AF_UNIX
                MemCopy VarPtr(u(2 + j)), b, n
                size = 2 + j + n + 1 - j
                Fd = socket(1, &H80801, 0)           ' SOCK_STREAM, SOCK_CLOEXEC, SOCK_NONBLOCK
                If Fd >= 0 Then If connect(Fd, VarPtr(u(0)), size) = 0 Then Dial = True Else CClose Fd
            End If
            MemFree b
            If Dial Then Exit For
        End If
    Next
    If Not Dial Then Exit Function
    mPhase = 2
    s = ""
    For i = 1 To Len(CStr(getuid()))
        s = s & Hex$(Asc(Mid$(CStr(getuid()), i, 1)))
    Next
    s = " AUTH EXTERNAL " & s & vbCrLf & "NEGOTIATE_UNIX_FD" & vbCrLf
    b = Utf8Of(s, n)
    MemByte(b) = 0                                  ' (a zero byte comes first)
    Give b, n
    MemFree b
    Ask "org.freedesktop.DBus", "/org/freedesktop/DBus", "org.freedesktop.DBus", "Hello"
End Function

' The daemon has gone, or does not want us.
Public Property Get IsOver() As Boolean
    IsOver = (mPhase < 0)
End Property

Private Sub Give(ByVal Address As LongLong, ByVal Bytes As LongLong)
    ' (these few bytes always fit in the socket's buffer)
    If send(Fd, Address, Bytes, &H4000) <> Bytes Then mPhase = -1       ' MSG_NOSIGNAL
End Sub

' ---------------------------------------------------------------- writing

' Calls a method with texts as arguments; gives the number that its answer will have in ReplyTo.
Public Function Ask(ByVal Whom As String, ByVal Where As String, ByVal Face As String, ByVal What As String, ParamArray Texts() As Variant) As Long
    Dim i As Long, lenAt As Long, s As String, bodyAt As Long
    mSerial = mSerial + 1
    Ask = mSerial
    mStart = mOutEnd
    PutLong &H1000100 + 108                         ' "l" (the low byte first), a call, no flags, version 1
    PutLong 0
    PutLong mSerial
    PutLong 0                                       ' (the length of the fields)
    PutField 1, "o", Where
    PutField 2, "s", Face
    PutField 3, "s", What
    PutField 6, "s", Whom
    s = String$(UBound(Texts) + 1, "s")
    If s <> "" Then PutField 8, "g", s
    MemLong(VarPtr(mOut(mStart + 12))) = mOutEnd - mStart - 16
    PutPad 8
    bodyAt = mOutEnd
    For i = 0 To UBound(Texts)
        PutText Texts(i)
    Next
    MemLong(VarPtr(mOut(mStart + 4))) = mOutEnd - bodyAt
    If mPhase = 0 Then SendAll
End Function

Private Sub SendAll()
    If mOutEnd > 0 Then Give VarPtr(mOut(0)), mOutEnd
    mOutEnd = 0
End Sub

Private Sub PutByte(ByVal Value As Byte)
    If mOutEnd > UBound(mOut) Then ReDim Preserve mOut(0 To mOutEnd * 2)
    mOut(mOutEnd) = Value
    mOutEnd = mOutEnd + 1
End Sub

Private Sub PutPad(ByVal Size As Long)
    Do While (mOutEnd - mStart) Mod Size <> 0
        PutByte 0
    Loop
End Sub

Private Sub PutLong(ByVal Value As Long)
    Dim i As Long
    PutPad 4
    For i = 0 To 3
        PutByte MemByte(VarPtr(Value) + i)
    Next
End Sub

Private Sub PutText(ByVal Text As String)
    Dim b As LongLong, n As LongLong, i As Long
    b = Utf8Of(Text, n)
    PutLong n
    For i = 0 To n
        PutByte MemByte(b + i)
    Next
    MemFree b
End Sub

Private Sub PutSignature(ByVal Text As String)
    Dim i As Long
    PutByte Len(Text)
    For i = 1 To Len(Text)
        PutByte Asc(Mid$(Text, i, 1))
    Next
    PutByte 0
End Sub

Private Sub PutField(ByVal Code As Byte, ByVal Sort As String, ByVal Value As String)
    PutPad 8
    PutByte Code
    PutSignature Sort
    If Sort = "g" Then PutSignature Value Else PutText Value
End Sub

' ---------------------------------------------------------------- reading

' The next message that is there: its members and places are those of this object until the next one. False: none, or it is over.
Public Function NextMessage() As Boolean
    Dim total As Long, fields As Long, code As Long, sort As String
    DropTaken
    Do
        If mPhase < 0 Then Exit Function
        If mPhase > 0 Then Greeted
        If mPhase = 0 And mInEnd >= 16 Then
            fields = InLong(12): total = InLong(4)
            If fields < 0 Or fields > MOST Or total < 0 Or total > MOST Then mPhase = -1: Exit Function
            total = (16 + fields + 7 And Not 7) + total
            If mInEnd >= total Then Exit Do
        End If
        If Not Receive() Then Exit Function
    Loop
    mTaken = total
    Kind = mIn(1)
    ReplyTo = 0: Path = "": Interface = "": Member = ""
    mAt = 16
    If mIn(0) <> 108 Then Kind = 0: NextMessage = True: Exit Function         ' (another machine's order of bytes: nobody here sends that)
    Do While mAt < 16 + fields
        ToPlace 8
        code = mIn(mAt): mAt = mAt + 1
        sort = ReadKind()
        Select Case code
        Case 1: Path = ReadText()
        Case 2: Interface = ReadText()
        Case 3: Member = ReadText()
        Case 5: ReplyTo = ReadLong()
        Case Else: SkipOne sort
        End Select
    Loop
    ToPlace 8
    NextMessage = True
End Function

Private Sub DropTaken()
    If mTaken = 0 Then Exit Sub
    ' descriptors that nobody took
    Do While mFdCount > 0 And mInEnd = mTaken
        CClose TakeFd()
    Loop
    mInEnd = mInEnd - mTaken
    If mInEnd > 0 Then MemCopy VarPtr(mIn(0)), VarPtr(mIn(mTaken)), mInEnd
    mTaken = 0
End Sub

' The daemon answers the greeting with a line for each thing asked.
Private Sub Greeted()
    Dim i As Long, b As LongLong, n As LongLong, s As String
    For i = 1 To mInEnd - 1
        If mIn(i) = 10 And mIn(i - 1) = 13 Then
            If mPhase = 2 And mIn(0) <> 79 Then mPhase = -1: Exit Sub          ' (not "OK ...")
            mPhase = mPhase - 1
            mTaken = i + 1
            DropTaken
            If mPhase > 0 Then Greeted: Exit Sub
            s = "BEGIN" & vbCrLf
            b = Utf8Of(s, n)
            Give b, n
            MemFree b
            If mPhase = 0 Then SendAll
            Exit Sub
        End If
    Next
End Sub

' What the socket has now, with descriptors. False: nothing.
Private Function Receive() As Boolean
    Dim m(0 To 6) As LongLong, v(0 To 1) As LongLong, c(0 To 15) As LongLong, n As LongLong, i As Long, k As Long
    If UBound(mIn) - mInEnd < 4096 Then ReDim Preserve mIn(0 To UBound(mIn) * 2 + 4096)
    v(0) = VarPtr(mIn(mInEnd)): v(1) = UBound(mIn) - mInEnd
    m(2) = VarPtr(v(0)): m(3) = 1                   ' msghdr: the buffers at 16, the control part at 32
    m(4) = VarPtr(c(0)): m(5) = 128
    n = recvmsg(Fd, VarPtr(m(0)), &H40000000)       ' MSG_CMSG_CLOEXEC
    If n < 0 Then
        If SysLastError() <> 11 And SysLastError() <> 4 Then mPhase = -1       ' EAGAIN, EINTR
        Exit Function
    End If
    If n = 0 Then mPhase = -1: Exit Function
    mInEnd = mInEnd + n
    If m(5) >= 20 And c(1) = &H100000001^ Then       ' SOL_SOCKET, SCM_RIGHTS
        k = (c(0) - 16) \ 4
        For i = 0 To k - 1
            If mFdCount > 15 Then CClose MemLong(VarPtr(c(2)) + i * 4) Else mFds(mFdCount) = MemLong(VarPtr(c(2)) + i * 4): mFdCount = mFdCount + 1
        Next
    End If
    Receive = True
End Function

' The first descriptor that came, or -1. Whoever takes it closes it.
Public Function TakeFd() As Long
    Dim i As Long
    TakeFd = -1
    If mFdCount = 0 Then Exit Function
    TakeFd = mFds(0)
    mFdCount = mFdCount - 1
    For i = 0 To mFdCount - 1
        mFds(i) = mFds(i + 1)
    Next
End Function

Private Function InLong(ByVal At As Long) As Long
    InLong = MemLong(VarPtr(mIn(At)))
End Function

Private Sub ToPlace(ByVal Size As Long)
    mAt = ((mAt + Size - 1) \ Size) * Size
End Sub

' A whole number (types u, i, h) or a Boolean (b).
Public Function ReadLong() As Long
    ToPlace 4
    If mAt + 4 > mTaken Then mAt = mTaken: Exit Function
    ReadLong = InLong(mAt)
    mAt = mAt + 4
End Function

' A text (s) or the path of an object (o).
Public Function ReadText() As String
    Dim n As Long
    n = ReadLong()
    If n < 0 Or n >= mTaken - mAt Then mAt = mTaken: Exit Function
    ReadText = Utf16Of(VarPtr(mIn(mAt)))
    mAt = mAt + n + 1
End Function

' The type of what follows (g): it stands before the value of a variant (v).
Public Function ReadKind() As String
    Dim n As Long
    If mAt >= mTaken Then Exit Function
    n = mIn(mAt)
    If mAt + n + 1 >= mTaken Then mAt = mTaken: Exit Function
    ReadKind = Utf16Of(VarPtr(mIn(mAt + 1)))
    mAt = mAt + n + 2
End Function

' An array of names with variants (a{sv}) follows: the place where it ends.
Public Function OpenNames() As Long
    Dim n As Long
    n = ReadLong()
    ToPlace 8
    If n < 0 Or n > mTaken - mAt Then n = 0
    OpenNames = mAt + n
End Function

' The next name in it, "" at the end.
Public Function ReadName(ByVal EndAt As Long) As String
    ToPlace 8
    If mAt < EndAt Then ReadName = ReadText()
End Function

' Passes over a value of the type Sort.
Public Sub SkipOne(ByVal Sort As String)
    Dim n As Long, i As Long
    Select Case Left$(Sort, 1)
    Case "y": mAt = mAt + 1
    Case "n", "q": ToPlace 2: mAt = mAt + 2
    Case "b", "i", "u", "h": n = ReadLong()
    Case "x", "t", "d": ToPlace 8: mAt = mAt + 8
    Case "s", "o": Sort = ReadText()
    Case "g": Sort = ReadKind()
    Case "v": SkipOne ReadKind()
    Case "a"
        n = ReadLong()
        If InStr("xtd({", Mid$(Sort, 2, 1)) > 0 Then ToPlace 8
        If n < 0 Or n > mTaken - mAt Then n = mTaken - mAt
        mAt = mAt + n
    Case "(", "{"
        ToPlace 8
        i = 2
        Do While i < Len(Sort)
            n = OneSort(Sort, i)
            SkipOne Mid$(Sort, i, n)
            i = i + n
        Loop
    Case Else: mAt = mTaken
    End Select
End Sub

' How many letters the type at place I of Sort has.
Private Function OneSort(ByVal Sort As String, ByVal I As Long) As Long
    Dim k As Long, deep As Long
    k = I
    Do While Mid$(Sort, k, 1) = "a"
        k = k + 1
    Loop
    Do
        Select Case Mid$(Sort, k, 1)
        Case "(", "{": deep = deep + 1
        Case ")", "}": deep = deep - 1
        End Select
        k = k + 1
    Loop Until deep <= 0 Or k > Len(Sort)
    OneSort = k - I
End Function
