Attribute VB_Name = "ConsoleData"
' What all Console objects share (vb6-lang/25-console.md): how many are shown, the input that was read and not used yet, and the
' colors. The systems' own parts are in SysConsole.bas of win-lib and lin-lib. Only std-lib sees these names.
Option Explicit

Private StateLock As LongLong           ' guards Shown, ForeNow, BackNow
Private Shown As Long
Private ForeNow As Long                 ' 0: the console's own color; a QBasic number + 1; COLOR_RGB + an RGB value
Private BackNow As Long
Public Const COLOR_RGB As Long = &H1000000

Private InGate As Long                  ' one thread at a time reads: 0 free, 1 taken, 2 taken and others wait
Private Const IN_SIZE As Long = 32768
Private InBuf(0 To 32767) As Byte       ' UTF-8, also from a console
Private InPos As Long
Private InLen As Long
Private InEnd As Long                   ' 1 once the input is over
Private InStarted As Long               ' 1 once the first byte was looked at (a byte-order mark may stand there)
Private SkipLf As Long                  ' 1 after a line that ended with CR: an LF that follows belongs to it

' ---------------------------------------------------------------- Show and Close

Public Sub ConsoleOpen()
    SysLockEnter StateLock
#If LockCheck Then
    LockOuter
#End If
    Shown = Shown + 1
    If Shown = 1 Then SysConsoleOpen
    SysLockLeave StateLock
End Sub

Public Sub ConsoleClose()
    SysLockEnter StateLock
#If LockCheck Then
    LockOuter
#End If
    Shown = Shown - 1
    If Shown = 0 Then
        If SysConsoleClose() Then
            ' the window is gone: a new one starts afresh
            InPos = 0: InLen = 0: InEnd = 0: InStarted = 0: SkipLf = 0
            ForeNow = 0: BackNow = 0
        End If
    End If
    SysLockLeave StateLock
End Sub

' ---------------------------------------------------------------- input

' Takes the right to read. A thread may keep it while it waits for the user, so the others sleep; one that must not wait gets False.
Private Function GateEnter(ByVal Wait As Boolean) As Boolean
    Dim ok As Boolean
    If AtomicCompareExchange(InGate, 1, 0) = 0 Then GateEnter = True: Exit Function
    If Not Wait Then Exit Function
    Do While AtomicExchange(InGate, 2) <> 0
        ok = SysWaitWhile(VarPtr(InGate), 2, -1)
    Loop
    GateEnter = True
End Function

Private Sub GateLeave()
    If AtomicExchange(InGate, 0) = 2 Then SysWakeAll VarPtr(InGate)
End Sub

' More input behind what is there; waits Milliseconds at most (-1: until something comes). False when nothing came, or the input is over.
Private Function Fill(ByVal Milliseconds As Long) As Boolean
    Dim n As LongLong
    If InEnd <> 0 Then Exit Function
    If Milliseconds >= 0 Then
        If Not SysInWait(Milliseconds) Then Exit Function
    End If
    If InPos > 0 Then
        InLen = InLen - InPos
        If InLen > 0 Then MemCopy VarPtr(InBuf(0)), VarPtr(InBuf(InPos)), InLen
        InPos = 0
    End If
    n = SysInRead(VarPtr(InBuf(InLen)), IN_SIZE - InLen)
    If n <= 0 Then InEnd = 1: Exit Function
    InLen = InLen + n
    Fill = True
End Function

' The next byte without taking it, or -1.
Public Function InPeek(ByVal Milliseconds As Long) As Long
    InPeek = -1
    If InPos >= InLen Then
        If Not Fill(Milliseconds) Then Exit Function
    End If
    InPeek = InBuf(InPos)
End Function

Public Sub InDrop()
    InPos = InPos + 1
End Sub

' Something was read and not used yet.
Public Function InLeft() As Boolean
    InLeft = (InPos < InLen)
End Function

' Looks for input past a byte-order mark at the start and past the LF of a line that is gone: 1 there is some, 0 not now, 2 it is over.
Private Function Ready(ByVal Milliseconds As Long) As Long
    Dim b As Long
    Do
        b = InPeek(Milliseconds)
        If b < 0 Then
            If InEnd <> 0 Then Ready = 2
            Exit Function
        End If
        If SkipLf <> 0 Then
            SkipLf = 0
            If b = 10 Then InPos = InPos + 1: GoTo Again
        End If
        If InStarted = 0 Then
            If b = &HEF Then
                Do While InLen - InPos < 3
                    If Not Fill(Milliseconds) Then
                        If InEnd <> 0 Then Exit Do
                        Exit Function
                    End If
                Loop
                InStarted = 1
                If InLen - InPos >= 3 Then
                    If InBuf(InPos + 1) = &HBB And InBuf(InPos + 2) = &HBF Then InPos = InPos + 3: GoTo Again
                End If
            End If
            InStarted = 1
        End If
        Ready = 1
        Exit Function
Again:
    Loop
End Function

' The next character. Broken bytes are U+FFFD. The result as Ready's.
Public Function InChar(ByVal Milliseconds As Long, ByRef Char As Long) As Long
    Dim b As Long, need As Long, low As Long, high As Long, j As Long, c As Long
    InChar = Ready(Milliseconds)
    If InChar <> 1 Then Exit Function
    b = InBuf(InPos)
    low = 128
    high = 191
    Select Case b
    Case Is < 128
        InPos = InPos + 1
        Char = b
        Exit Function
    Case 194 To 223: need = 1: c = b And 31
    Case 224 To 239
        need = 2: c = b And 15
        If b = 224 Then low = 160
        If b = 237 Then high = 159
    Case 240 To 244
        need = 3: c = b And 7
        If b = 240 Then low = 144
        If b = 244 Then high = 143
    End Select
    Char = &HFFFD&
    For j = 1 To need
        If InPos + j >= InLen Then
            If Not Fill(Milliseconds) Then
                ' cut off by the end, or the rest has not come yet
                If InEnd <> 0 Then InPos = InPos + j Else InChar = 0
                Exit Function
            End If
        End If
        b = InBuf(InPos + j)
        If b < low Or b > high Then InPos = InPos + j: Exit Function
        c = c * 64 + (b And 63)
        low = 128
        high = 191
    Next
    If need > 0 Then Char = c
    InPos = InPos + need + 1
End Function

Public Function ConsoleAtEnd() As Boolean
    Dim ok As Boolean
    ok = GateEnter(True)
    SysKeyMode False
    ConsoleAtEnd = (Ready(-1) = 2)
    GateLeave
End Function

Public Function ConsoleLine() As String
    Dim buf As LongLong, room As LongLong, n As LongLong, c As Long, e As Long, more As LongLong, s As LongLong, ok As Boolean
    ok = GateEnter(True)
    SysKeyMode False
    If Ready(-1) = 2 Then GateLeave: RaiseNumber 62
    Do
        ' (two units more than are used, and a character may need both)
        If n + 2 > room Then
            more = SysAlloc(room * 4 + 512)
            If more = 0 Then e = 7: Exit Do
            If n > 0 Then MemCopy more, buf, n * 2
            SysFree buf
            buf = more
            room = room * 2 + 256
        End If
        If InPos < InLen Then c = InBuf(InPos) Else c = 128
        If c < 128 Then
            InPos = InPos + 1
        ElseIf InChar(-1, c) = 2 Then
            Exit Do
        End If
        If c = 10 Then Exit Do
        If c = 13 Then SkipLf = 1: Exit Do
        If c >= 65536 Then
            MemInteger(buf + n * 2) = (c - 65536) \ 1024 + &HD800
            n = n + 1
            c = ((c And 1023) Or &HDC00&) - 65536
        ElseIf c > 32767 Then
            c = c - 65536
        End If
        MemInteger(buf + n * 2) = c
        n = n + 1
    Loop
    ' the LF of a CR LF that is here already goes now, so that it is no key for InKey
    If SkipLf <> 0 And InPos < InLen Then
        SkipLf = 0
        If InBuf(InPos) = 10 Then InPos = InPos + 1
    End If
    GateLeave
    If e <> 0 Then SysFree buf: RaiseNumber e
    s = StrAlloc(n * 2)
    If n > 0 Then MemCopy s, buf, n * 2
    MemInteger(s + n * 2) = 0
    SysFree buf
    ConsoleLine = StrTake(s)
End Function

' ---------------------------------------------------------------- keys

' A key as InKey and ReadKey give it: Char, or when that is 0 ChrW$(0) and Code.
Public Function ConsoleKey(ByVal Wait As Boolean) As String
    Dim st As Long, c As Long, code As Long, ms As Long
    If Not GateEnter(Wait) Then Exit Function
    If Wait Then ms = -1
    If InEnd <> 0 And InPos >= InLen Then
        st = 2
    ElseIf SysInIsConsole() Then
        SysKeyMode True
        st = SysReadKey(ms, c, code)
    Else
        st = InChar(ms, c)
        If st = 1 And c = 0 Then code = -1
    End If
    GateLeave
    If st = 2 And Wait Then RaiseNumber 62
    If st <> 1 Then Exit Function
    If c >= 65536 Then
        ConsoleKey = ChrW$(((c - 65536) \ 1024) Or &HD800&) & ChrW$((c And 1023) Or &HDC00&)
    ElseIf c <> 0 Or code = -1 Then
        ConsoleKey = ChrW$(c)
    Else
        ConsoleKey = ChrW$(0) & ChrW$(code)
    End If
End Function

' QBasic's code of a key without a character, 0 for none. Key is Windows' number of it (vbKeyUp ...).
Public Function KeyCode(ByVal Key As Long, ByVal Shift As Boolean, ByVal Ctrl As Boolean, ByVal Alt As Boolean) As Long
    Dim k As Long
    Select Case Key
    Case 112 To 121                     ' F1 to F10
        k = Key - 112
        If Alt Then
            KeyCode = 104 + k
        ElseIf Ctrl Then
            KeyCode = 94 + k
        ElseIf Shift Then
            KeyCode = 84 + k
        Else
            KeyCode = 59 + k
        End If
    Case 122, 123                       ' F11 and F12
        k = Key - 122
        If Alt Then
            KeyCode = 139 + k
        ElseIf Ctrl Then
            KeyCode = 137 + k
        ElseIf Shift Then
            KeyCode = 135 + k
        Else
            KeyCode = 133 + k
        End If
    Case 36: KeyCode = Moved(71, 119, Ctrl, Alt)
    Case 38: KeyCode = Moved(72, 141, Ctrl, Alt)
    Case 33: KeyCode = Moved(73, 132, Ctrl, Alt)
    Case 37: KeyCode = Moved(75, 115, Ctrl, Alt)
    Case 39: KeyCode = Moved(77, 116, Ctrl, Alt)
    Case 35: KeyCode = Moved(79, 117, Ctrl, Alt)
    Case 40: KeyCode = Moved(80, 145, Ctrl, Alt)
    Case 34: KeyCode = Moved(81, 118, Ctrl, Alt)
    Case 45: KeyCode = Moved(82, 146, Ctrl, Alt)
    Case 46: KeyCode = Moved(83, 147, Ctrl, Alt)
    End Select
End Function

Private Function Moved(ByVal Plain As Long, ByVal WithCtrl As Long, ByVal Ctrl As Boolean, ByVal Alt As Boolean) As Long
    If Alt Then
        Moved = Plain + 80
    ElseIf Ctrl Then
        Moved = WithCtrl
    Else
        Moved = Plain
    End If
End Function

' QBasic's code of Alt with a letter or a digit, 0 for other characters.
Public Function AltCode(ByVal Char As Long) As Long
    Dim p As Long
    If Char >= 97 And Char <= 122 Then Char = Char - 32
    Select Case Char
    Case 49 To 57: AltCode = Char + 71
    Case 48: AltCode = 129
    Case 65 To 90
        p = InStr("QWERTYUIOP....ASDFGHJKL.....ZXCVBNM", Chr$(Char))
        AltCode = p + 15
    End Select
End Function

' ---------------------------------------------------------------- colors

' A color that is &H80000000 was not given. Highest is the highest number allowed.
Public Sub ConsoleColor(ByVal Fore As Long, ByVal Back As Long, ByVal Highest As Long, ByVal Kind As Long)
    Dim f As Long, b As Long
    If Fore <> &H80000000 And (Fore < 0 Or Fore > Highest) Then RaiseNumber 5
    If Back <> &H80000000 And (Back < 0 Or Back > Highest) Then RaiseNumber 5
    If Not SysOutIsConsole() Then Exit Sub
    If Kind = 0 Then Kind = 1
    SysLockEnter StateLock
    If Fore <> &H80000000 Then ForeNow = Fore + Kind
    If Back <> &H80000000 Then BackNow = Back + Kind
    f = ForeNow
    b = BackNow
    SysLockLeave StateLock
    SysColor f, b
End Sub

Public Sub ConsoleColorReset()
    If Not SysOutIsConsole() Then Exit Sub
    SysLockEnter StateLock
    ForeNow = 0
    BackNow = 0
    SysLockLeave StateLock
    SysColor 0, 0
End Sub

' The QBasic number of a color that is not 0 (the console's own): itself, or the nearest one of an RGB value.
Public Function ColorNumber(ByVal Value As Long) As Long
    Dim k As Long, q As Long, d As Long, best As Long
    If Value < COLOR_RGB Then ColorNumber = Value - 1: Exit Function
    best = 1000000
    For k = 0 To 15
        q = QBColor(k)
        d = Apart(Value, q) + Apart(Value \ 256, q \ 256) + Apart(Value \ 65536, q \ 65536)
        If d < best Then best = d: ColorNumber = k
    Next
End Function

Private Function Apart(ByVal A As Long, ByVal B As Long) As Long
    A = (A And 255) - (B And 255)
    Apart = A * A
End Function

' "r;g;b" of an RGB value.
Public Function ColorParts(ByVal Value As Long) As String
    ColorParts = CStr(Value And 255) & ";" & CStr((Value \ 256) And 255) & ";" & CStr((Value \ 65536) And 255)
End Function
