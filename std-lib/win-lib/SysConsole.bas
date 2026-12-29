Attribute VB_Name = "SysConsole"
' The Windows side of the Console object (std-lib's ConsoleData.bas): its window, keys and colors. Only std-lib sees these names.
' lin-lib has a module with the same procedures.
Option Explicit

Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function SetStdHandle Lib "kernel32" (ByVal nStdHandle As Long, ByVal hHandle As LongPtr) As Long
Private Declare Function GetFileType Lib "kernel32" (ByVal hFile As LongPtr) As Long
Private Declare Function AllocConsole Lib "kernel32" () As Long
Private Declare Function FreeConsole Lib "kernel32" () As Long
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, ByVal lpMode As LongPtr) As Long
Private Declare Function SetConsoleMode Lib "kernel32" (ByVal hConsoleHandle As LongPtr, ByVal dwMode As Long) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBufferSize As Long, _
    ByVal lpBytesRead As LongPtr, ByVal lpTotalBytesAvail As LongPtr, ByVal lpBytesLeftThisMessage As LongPtr) As Long
Private Declare Function GetNumberOfConsoleInputEvents Lib "kernel32" (ByVal hConsoleInput As LongPtr, _
    ByVal lpcNumberOfEvents As LongPtr) As Long
Private Declare Function ReadConsoleInputW Lib "kernel32" (ByVal hConsoleInput As LongPtr, ByVal lpBuffer As LongPtr, _
    ByVal nLength As Long, ByVal lpNumberOfEventsRead As LongPtr) As Long
Private Declare Function GetConsoleScreenBufferInfo Lib "kernel32" (ByVal hConsoleOutput As LongPtr, _
    ByVal lpConsoleScreenBufferInfo As LongPtr) As Long
Private Declare Function SetConsoleTextAttribute Lib "kernel32" (ByVal hConsoleOutput As LongPtr, ByVal wAttributes As Long) As Long

Private Const H_INPUT As Long = -10
Private Const H_OUTPUT As Long = -11
Private Const H_ERROR As Long = -12
Private Const FILE_TYPE_PIPE As Long = 3
Private Const READ_AND_WRITE As Long = &HC0000000
Private Const VT_PROCESSING As Long = 4

Private OwnWindow As Long               ' 1: Show opened a window (this and the next two: guarded by ConsoleData's StateLock)
Private OpenedIn As LongLong            ' the window's handles that had to be opened here, else 0
Private OpenedOut As LongLong
Private NotGiven As Long                ' the standard handles the program was not given: 1 input, 2 output

Private RepeatCount As Long             ' a held key that comes as one event is given this many times more (guarded by InGate)
Private RepeatChar As Long
Private RepeatCode As Long
Private HighHalf As Long                ' the first half of a character above U+FFFF, waiting for the second

Private ColorLock As LongLong           ' guards the rest
Private Colored As Long                 ' 1: OwnColors is known and a color is set
Private OwnColors As Long
Private SetVt As Long                   ' 1: the console takes sequences because of this module

' ---------------------------------------------------------------- the window

Private Function Usable(ByVal Which As Long) As Boolean
    Dim h As LongLong
    h = GetStdHandle(Which)
    If h = 0 Or h = -1 Then Exit Function
    ' (a program started from the desktop may find the number of a screen there)
    Usable = (GetFileType(h) <> 0)
End Function

' At the first Show: a windowed program that was given no standard output opens a window.
Public Sub SysConsoleOpen()
    Dim hIn As LongLong, hErr As LongLong, ok As Long
    If ProjectConsole <> 0 Then Exit Sub
    If Usable(H_OUTPUT) Then Exit Sub
    If Usable(H_INPUT) Then hIn = GetStdHandle(H_INPUT)
    If Usable(H_ERROR) Then hErr = GetStdHandle(H_ERROR)
    If AllocConsole() = 0 Then Exit Sub
    OwnWindow = 1
    NotGiven = 2
    If Not Usable(H_OUTPUT) Then
        OpenedOut = CreateFileW(StrPtr("CONOUT$"), READ_AND_WRITE, 3, 0, 3, 0, 0)
        ok = SetStdHandle(H_OUTPUT, OpenedOut)
    End If
    If hIn <> 0 Then
        ok = SetStdHandle(H_INPUT, hIn)
    Else
        NotGiven = 3
        If Not Usable(H_INPUT) Then
            OpenedIn = CreateFileW(StrPtr("CONIN$"), READ_AND_WRITE, 3, 0, 3, 0, 0)
            ok = SetStdHandle(H_INPUT, OpenedIn)
        End If
    End If
    ' without a standard error an unhandled error shows a box: the window closes with the program
    ok = SetStdHandle(H_ERROR, hErr)
End Sub

' At the last Close. True: the window is gone.
Public Function SysConsoleClose() As Boolean
    Dim ok As Long
    SysLockEnter ColorLock
    If SetVt <> 0 Then VtOff
    If OwnWindow <> 0 Then Colored = 0
    SysLockLeave ColorLock
    If OwnWindow = 0 Then Exit Function
    ok = FreeConsole()
    If OpenedOut <> 0 Then ok = CloseHandle(OpenedOut)
    If OpenedIn <> 0 Then ok = CloseHandle(OpenedIn)
    OpenedOut = 0
    OpenedIn = 0
    ok = SetStdHandle(H_OUTPUT, 0)
    If (NotGiven And 1) <> 0 Then ok = SetStdHandle(H_INPUT, 0)
    RepeatCount = 0
    HighHalf = 0
    OwnWindow = 0
    SysConsoleClose = True
End Function

Private Function IsConsole(ByVal Which As Long) As Boolean
    Dim mode As Long
    IsConsole = (GetConsoleMode(GetStdHandle(Which), VarPtr(mode)) <> 0)
End Function

Public Function SysInIsConsole() As Boolean
    SysInIsConsole = IsConsole(H_INPUT)
End Function

Public Function SysOutIsConsole() As Boolean
    SysOutIsConsole = IsConsole(H_OUTPUT)
End Function

' ---------------------------------------------------------------- input

' Whether a read would not wait: something is there, or the input is over. Only asked with 0 here (a pipe that InKey reads).
Public Function SysInWait(ByVal Milliseconds As Long) As Boolean
    Dim h As LongLong, n As Long
    SysInWait = True
    h = GetStdHandle(H_INPUT)
    If GetFileType(h) <> FILE_TYPE_PIPE Then Exit Function
    If PeekNamedPipe(h, 0, 0, 0, VarPtr(n), 0) = 0 Then Exit Function
    SysInWait = (n > 0)
End Function

' Waits for input and gives the number of bytes, 0 at its end.
Public Function SysInRead(ByVal Address As LongLong, ByVal Bytes As LongLong) As LongLong
    Dim e As Long
    e = SysFileRead(GetStdHandle(H_INPUT), -1, Address, Bytes, SysInRead)
    If e <> 0 Then SysInRead = 0
End Function

' (Windows gives keys without changing how lines are read.)
Public Sub SysKeyMode(ByVal Keys As Boolean)
End Sub

' The next key of a console: 1 and its character, or 0 and its code; 0 when none waits; 2 when the input is over.
Public Function SysReadKey(ByVal Milliseconds As Long, ByRef Char As Long, ByRef Code As Long) As Long
    Dim h As LongLong, n As Long, r(0 To 2) As LongLong, p As LongLong
    ' (what a line read left behind)
    If InLeft() Then SysReadKey = InChar(0, Char): Exit Function
    If RepeatCount > 0 Then
        RepeatCount = RepeatCount - 1
        Char = RepeatChar
        Code = RepeatCode
        SysReadKey = 1
        Exit Function
    End If
    h = GetStdHandle(H_INPUT)
    p = VarPtr(r(0))
    Do
        If Milliseconds >= 0 Then
            If GetNumberOfConsoleInputEvents(h, VarPtr(n)) = 0 Then Exit Function
            If n = 0 Then Exit Function
        End If
        If ReadConsoleInputW(h, p, 1, VarPtr(n)) = 0 Then SysReadKey = 2: Exit Function
        If n > 0 And MemInteger(p) = 1 Then
            If KeyOf(p, Char, Code) Then
                RepeatCount = MemInteger(p + 8) - 1
                If MemLong(p + 4) = 0 Then RepeatCount = 0
                RepeatChar = Char
                RepeatCode = Code
                SysReadKey = 1
                Exit Function
            End If
        End If
    Loop
End Function

' What a key event at P gives; False for nothing.
Private Function KeyOf(ByVal P As LongLong, ByRef Char As Long, ByRef Code As Long) As Boolean
    Dim key As Long, u As Long, state As Long, alt As Boolean, ctrl As Boolean, shift As Boolean, first As Long
    key = MemInteger(P + 10)
    u = MemInteger(P + 14) And 65535
    state = MemLong(P + 16)
    Char = 0
    Code = 0
    If MemLong(P + 4) = 0 Then
        ' a character typed as Alt and its number comes when Alt goes up
        If key <> 18 Or u = 0 Then Exit Function
    Else
        alt = (state And 3) <> 0
        ctrl = (state And 12) <> 0
        shift = (state And 16) <> 0
        If alt And ctrl And u <> 0 Then alt = False        ' (AltGr)
        If u = 0 Then
            ' (Alt with the keys of the number pad types a number)
            If alt And key >= 33 And key <= 46 And (state And 256) = 0 Then Exit Function
            Code = KeyCode(key, shift, ctrl, alt)
            KeyOf = (Code <> 0)
            Exit Function
        End If
        If alt Then Code = AltCode(u)
        If u = 9 And shift Then Code = 15
        If Code <> 0 Then KeyOf = True: Exit Function
    End If
    If u >= &HD800& And u <= &HDBFF& Then HighHalf = u: Exit Function
    first = HighHalf
    HighHalf = 0
    If u >= &HDC00& And u <= &HDFFF& And first <> 0 Then u = 65536 + (first - &HD800&) * 1024 + (u - &HDC00&)
    Char = u
    KeyOf = True
End Function

' ---------------------------------------------------------------- colors

Private Sub VtOff()
    Dim h As LongLong, mode As Long, ok As Long
    h = GetStdHandle(H_OUTPUT)
    If GetConsoleMode(h, VarPtr(mode)) <> 0 Then ok = SetConsoleMode(h, mode And Not VT_PROCESSING)
    SetVt = 0
End Sub

' Fore and Back as ConsoleData keeps them. The console gets its own 16 colors, and over them the RGB values as sequences, which it
' takes only while there are any.
Public Sub SysColor(ByVal Fore As Long, ByVal Back As Long)
    Dim h As LongLong, info(0 To 2) As LongLong, c As Long, mode As Long, ok As Long, seq As String, vt As Boolean
    If Fore >= COLOR_RGB Then seq = ChrW$(27) & "[38;2;" & ColorParts(Fore) & "m"
    If Back >= COLOR_RGB Then seq = seq & ChrW$(27) & "[48;2;" & ColorParts(Back) & "m"
    h = GetStdHandle(H_OUTPUT)
    SysLockEnter ColorLock
    If Colored = 0 Then
        ok = GetConsoleScreenBufferInfo(h, VarPtr(info(0)))
        OwnColors = MemInteger(VarPtr(info(0)) + 8) And 65535
        Colored = 1
    End If
    c = OwnColors
    If Fore <> 0 Then c = (c And Not 15) Or ColorNumber(Fore)
    If Back <> 0 Then c = (c And Not 240) Or ColorNumber(Back) * 16
    ok = SetConsoleTextAttribute(h, c)
    If Fore = 0 And Back = 0 Then Colored = 0
    If seq = "" Then
        If SetVt <> 0 Then VtOff
    ElseIf GetConsoleMode(h, VarPtr(mode)) <> 0 Then
        vt = (mode And VT_PROCESSING) <> 0
        If Not vt Then
            If SetConsoleMode(h, mode Or VT_PROCESSING) <> 0 Then SetVt = 1: vt = True
        End If
    End If
    SysLockLeave ColorLock
    If vt Then SysWriteOut seq
End Sub
