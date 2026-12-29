Attribute VB_Name = "SysConsole"
' The Linux side of the Console object (std-lib's ConsoleData.bas): the terminal's keys and colors. Only std-lib sees these names.
' win-lib has a module with the same procedures.
Option Explicit

Private Declare Function CRead Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function CPoll Lib "libc.so.6" Alias "poll" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function isatty Lib "libc.so.6" (ByVal Fd As Long) As Long
Private Declare Function tcgetattr Lib "libc.so.6" (ByVal Fd As Long, ByVal Settings As LongPtr) As Long
Private Declare Function tcsetattr Lib "libc.so.6" (ByVal Fd As Long, ByVal When As Long, ByVal Settings As LongPtr) As Long
Private Declare Function tcgetpgrp Lib "libc.so.6" (ByVal Fd As Long) As Long
Private Declare Function getpgrp Lib "libc.so.6" () As Long
Private Declare Function sigaction Lib "libc.so.6" (ByVal Number As Long, ByVal NewAction As LongPtr, ByVal OldAction As LongPtr) As Long
Private Declare Function CRaise Lib "libc.so.6" Alias "raise" (ByVal Number As Long) As Long
Private Declare Function ErrnoAt Lib "libc.so.6" Alias "__errno_location" () As LongPtr

Private Const EINTR As Long = 4
Private Const EAGAIN As Long = 11
Private Const POLLIN As LongLong = 4294967296^      ' in a pollfd made as one LongLong, whose lower half is the descriptor
Private Const SIGPIPE As Long = 13
Private Const SA_RESTART As Long = &H10000000
Private Const ACTION_SIZE As Long = 152             ' struct sigaction: the handler, 128 bytes of mask, the flags at +136

Private KeysOn As Long                  ' 1: the terminal gives keys at once, without echo
Private Before(0 To 7) As LongLong      ' its settings before that (struct termios: 60 bytes)
Private Actions(0 To 94) As LongLong    ' what the five signals did before

' ---------------------------------------------------------------- Show and Close

' Linux has no windows for consoles: the program uses the input and output it has.
Public Sub SysConsoleOpen()
    Dim a(0 To 18) As LongLong, rc As Long
    ' writing where nobody reads any more must not end the program. A handler that does nothing, not SIG_IGN, which programs
    ' started by this one would get too
    rc = sigaction(SIGPIPE, 0, VarPtr(a(0)))
    If rc <> 0 Or a(0) <> 0 Then Exit Sub
    a(0) = AddressOf OnBrokenPipe
    a(17) = SA_RESTART
    rc = sigaction(SIGPIPE, VarPtr(a(0)), 0)
End Sub

Private Sub OnBrokenPipe(ByVal Number As Long)
End Sub

Public Function SysConsoleClose() As Boolean
    SysKeyMode False
End Function

Public Function SysInIsConsole() As Boolean
    SysInIsConsole = (isatty(0) <> 0)
End Function

Public Function SysOutIsConsole() As Boolean
    SysOutIsConsole = (isatty(1) <> 0)
End Function

' ---------------------------------------------------------------- input

' Whether something comes within Milliseconds, or the input is over.
Public Function SysInWait(ByVal Milliseconds As Long) As Boolean
    Dim p As LongLong
    p = POLLIN
    SysInWait = (CPoll(VarPtr(p), 1, Milliseconds) > 0)
End Function

' Waits for input and gives the number of bytes, 0 at its end.
Public Function SysInRead(ByVal Address As LongLong, ByVal Bytes As LongLong) As LongLong
    Dim keys As Long, e As Long
    keys = KeysOn
    Do
        ' a signal interrupts poll always, read only sometimes; the terminal then has its own settings again (OnSignal)
        If Not SysInWait(-1) Then
            If keys <> 0 Then SysKeyMode True
        Else
            SysInRead = CRead(0, Address, Bytes)
            If SysInRead >= 0 Then Exit Do
            e = SysLastError()
            If e <> EINTR And e <> EAGAIN Then SysInRead = 0: Exit Do
        End If
    Loop
End Function

' Keys: the terminal gives every key at once and does not show it. It stays so until a line is read, the last Close, or the end of
' the program (keys pressed between two calls of InKey are not shown either). Signals give the settings back before they act.
Public Sub SysKeyMode(ByVal Keys As Boolean)
    Dim t(0 To 7) As LongLong, p As LongLong, rc As Long
    If Not Keys Then
        If KeysOn <> 0 Then GiveBack
        Exit Sub
    End If
    If KeysOn <> 0 Then Exit Sub
    If tcgetattr(0, VarPtr(Before(0))) <> 0 Then Exit Sub
    p = VarPtr(t(0))
    MemCopy p, VarPtr(Before(0)), 60
    MemLong(p) = MemLong(p) And Not &H1C0                   ' ICRNL, IGNCR, INLCR: Enter is Chr(13)
    MemLong(p + 12) = MemLong(p + 12) And Not &H800A&       ' ICANON, ECHO, IEXTEN
    MemByte(p + 17 + 5) = 0                                 ' VTIME
    MemByte(p + 17 + 6) = 1                                 ' VMIN
    Catch 1, 0                                              ' HUP
    Catch 2, 1                                              ' INT
    Catch 3, 2                                              ' QUIT
    Catch 15, 3                                             ' TERM
    Catch 20, 4                                             ' TSTP
    ConsoleAtExit = AddressOf AtExit
    KeysOn = 1
    rc = tcsetattr(0, 0, VarPtr(t(0)))
End Sub

' The terminal's settings as they were; not while another program has the terminal.
Private Sub GiveBack()
    Dim rc As Long
    KeysOn = 0
    If tcgetpgrp(0) = getpgrp() Then rc = tcsetattr(0, 0, VarPtr(Before(0)))
End Sub

' At the end of the program (Runtime.EndProgram), called as Files.FilesEnd.
Public Function AtExit(ByVal Block As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    If KeysOn <> 0 Then GiveBack
End Function

Private Sub Catch(ByVal Number As Long, ByVal Place As Long)
    Dim a(0 To 18) As LongLong, old(0 To 18) As LongLong, rc As Long
    If sigaction(Number, 0, VarPtr(old(0))) <> 0 Then Exit Sub
    a(0) = AddressOf OnSignal
    a(17) = SA_RESTART
    If old(0) = 1 Or old(0) = a(0) Then Exit Sub             ' the signal is ignored, or caught already
    MemCopy VarPtr(Actions(Place * 19)), VarPtr(old(0)), ACTION_SIZE
    rc = sigaction(Number, VarPtr(a(0)), 0)
End Sub

' Gives the terminal back, then lets the signal do what it did before: it comes again when this procedure has ended. The next key
' that is read changes the terminal again.
Private Sub OnSignal(ByVal Number As Long)
    Dim rc As Long, e As Long, k As Long
    e = MemLong(ErrnoAt())
    If KeysOn <> 0 Then GiveBack
    Select Case Number
    Case 1 To 3: k = Number - 1
    Case 15: k = 3
    Case Else: k = 4
    End Select
    rc = sigaction(Number, VarPtr(Actions(k * 19)), 0)
    rc = CRaise(Number)
    MemLong(ErrnoAt()) = e
End Sub

' ---------------------------------------------------------------- keys

' The next key of the terminal: 1 and its character, or 0 and its code; 0 when none waits; 2 when the input is over.
Public Function SysReadKey(ByVal Milliseconds As Long, ByRef Char As Long, ByRef Code As Long) As Long
    Dim c As Long, b As Long
    Do
        Code = 0
        SysReadKey = InChar(Milliseconds, Char)
        If SysReadKey <> 1 Then Exit Function
        If Char = 27 Then
            ' a sequence follows at once; the Esc key comes alone
            b = InPeek(25)
            If b = 91 Or b = 79 Then
                InDrop
                Char = 0
                If Sequence(b, Char, Code) Then Exit Function
            Else
                If b > 0 Then c = AltCode(b) Else c = 0
                If c <> 0 Then InDrop: Char = 0: Code = c
                Exit Function
            End If
        Else
            Select Case Char
            Case 0: Char = 32                               ' Ctrl+Space
            Case 10: Char = 13                              ' Enter, typed while the terminal still gave lines
            Case MemByte(VarPtr(Before(0)) + 17 + 2): Char = 8       ' the Backspace key
            End Select
            Exit Function
        End If
    Loop
End Function

' The rest of a terminal's sequence after Esc and Start ("[" or "O"). False: a key that has no code.
Private Function Sequence(ByVal Start As Long, ByRef Char As Long, ByRef Code As Long) As Boolean
    Dim b As Long, n(0 To 1) As Long, k As Long, key As Long, m As Long
    b = InPeek(25)
    If b < 0 Then
        ' Alt with "[", or with O
        If Start = 79 Then Code = AltCode(79) Else Char = Start
        Sequence = True
        Exit Function
    End If
    Do
        Select Case b
        Case 48 To 57: If n(k) < 1000 Then n(k) = n(k) * 10 + b - 48
        Case 59: k = 1
        Case 91                                             ' Linux' own console: Esc [ [ A to E are F1 to F5
            InDrop
            b = InPeek(25)
            If b >= 65 And b <= 69 Then key = b + 47
            Exit Do
        Case 32 To 63
        Case Else: Exit Do
        End Select
        InDrop
        b = InPeek(25)
        If b < 0 Then Exit Function
    Loop
    If b >= 0 Then InDrop
    If Start = 79 And k = 0 Then n(1) = n(0)                ' (Esc O 5 P)
    If key = 0 Then
        Select Case b
        Case 65: key = 38
        Case 66: key = 40
        Case 67: key = 39
        Case 68: key = 37
        Case 70: key = 35
        Case 72: key = 36
        Case 80 To 83: key = b + 32                         ' F1 to F4
        Case 77: If Start = 79 Then Char = 13: Sequence = True: Exit Function
        Case 90: Code = 15: Sequence = True: Exit Function  ' Shift+Tab
        Case 126
            Select Case n(0)
            Case 1, 7: key = 36
            Case 2: key = 45
            Case 3: key = 46
            Case 4, 8: key = 35
            Case 5: key = 33
            Case 6: key = 34
            Case 11 To 15: key = n(0) + 101
            Case 17 To 21: key = n(0) + 100
            Case 23, 24: key = n(0) + 99
            End Select
        End Select
    End If
    m = n(1) - 1
    If m < 0 Then m = 0
    Code = KeyCode(key, (m And 1) <> 0, (m And 4) <> 0, (m And 2) <> 0)
    Sequence = (Code <> 0)
End Function

' ---------------------------------------------------------------- colors

' Fore and Back as ConsoleData keeps them. A color that was not set is left out, so the terminal keeps the one it has.
Public Sub SysColor(ByVal Fore As Long, ByVal Back As Long)
    Dim s As String, full As Boolean
    If Fore = 0 And Back = 0 Then
        s = "0"
    Else
        Select Case SysEnvironment("COLORTERM")
        Case "truecolor", "24bit": full = True
        End Select
        If Fore <> 0 Then s = ColorPart(Fore, 30, full)
        If Back <> 0 Then
            If s <> "" Then s = s & ";"
            s = s & ColorPart(Back, 40, full)
        End If
    End If
    SysWriteOut ChrW$(27) & "[" & s & "m"
End Sub

Private Function ColorPart(ByVal Value As Long, ByVal Base As Long, ByVal Full As Boolean) As String
    Dim q As Long
    If Full And Value >= COLOR_RGB Then ColorPart = CStr(Base + 8) & ";2;" & ColorParts(Value): Exit Function
    q = ColorNumber(Value)
    If q > 7 Then Base = Base + 60
    ' QBasic's bits are blue, green, red; the terminal's red, green, blue
    ColorPart = CStr(Base + (q And 1) * 4 + (q And 2) + ((q And 4) \ 4))
End Function
