Attribute VB_Name = "AppData"
' What the App object knows and keeps (vb6-lang/24-app-and-globals.md "App"), one for the whole program, and its log. Only
' std-lib sees these names.
Option Explicit

Public Const APP_TITLE As Long = 0
Public Const APP_HELPFILE As Long = 1
Public Const APP_LOGPATH As Long = 2
Public Const APP_BUSYTITLE As Long = 3
Public Const APP_BUSYTEXT As Long = 4
Public Const APP_PENDINGTITLE As Long = 5
Public Const APP_PENDINGTEXT As Long = 6

Public Const APP_BUSYTIME As Long = 0
Public Const APP_BUSYRAISE As Long = 1
Public Const APP_PENDINGTIME As Long = 2
Public Const APP_TASKHIDDEN As Long = 3
Private Const APP_LOGMODE As Long = 4

Private AppLock As LongLong                        ' guards Texts, TextSet
Private Texts(0 To 6) As String
Private TextSet(0 To 6) As Long                    ' the program gave the text
Private Numbers(0 To 4) As Long                    ' as the difference from what the number starts as
Private Earlier As Long                            ' App.PrevInstance (AppStart; read only afterwards)

' ---------------------------------------------------------------- what the program can change

Public Function AppText(ByVal Which As Long) As String
    Dim given As Long
    SysLockEnter AppLock
    given = TextSet(Which)
    If given <> 0 Then AppText = Texts(Which)
    SysLockLeave AppLock
    If given <> 0 Then Exit Function
    Select Case Which
    Case APP_TITLE: AppText = ProjectTitleText
    Case APP_HELPFILE: AppText = ProjectHelpText
    Case APP_BUSYTITLE, APP_PENDINGTITLE: AppText = AppText(APP_TITLE)
    End Select
End Function

Public Sub AppTextLet(ByVal Which As Long, ByVal Value As String)
    SysLockEnter AppLock
    ' the texts change places, so nothing is copied inside the lock
    MemSwap VarPtr(Texts(Which)), VarPtr(Value)
    TextSet(Which) = 1
    SysLockLeave AppLock
End Sub

Private Sub MemSwap(ByVal A As LongLong, ByVal B As LongLong)
    Dim t As LongLong
    t = MemLongLong(A)
    MemLongLong(A) = MemLongLong(B)
    MemLongLong(B) = t
End Sub

' The caption of a box that gives none itself.
Public Function AppTitle() As String
    AppTitle = AppText(APP_TITLE)
End Function

Private Function StartsAs(ByVal Which As Long) As Long
    Select Case Which
    Case APP_BUSYTIME: StartsAs = 10000
    Case APP_PENDINGTIME: StartsAs = 5000
    Case APP_LOGMODE: StartsAs = 1
    End Select
End Function

Public Function AppNumber(ByVal Which As Long) As Long
    AppNumber = AtomicAdd(Numbers(Which), 0) Xor StartsAs(Which)
End Function

Public Sub AppNumberLet(ByVal Which As Long, ByVal Value As Long)
    Dim old As Long
    old = AtomicExchange(Numbers(Which), Value Xor StartsAs(Which))
End Sub

' ---------------------------------------------------------------- the program's file

' The name of the program's file in Path (its whole path), and where it starts.
Private Function NameStart(Path As String) As LongLong
    NameStart = InStrRev(Path, SysPathMark()) + 1
End Function

Public Function AppFolder() As String
    Dim p As String, n As LongLong
    p = SysExePath()
    If ProjectLive <> 0 Then p = LiveFolder
    n = NameStart(p) - 2                           ' without the mark
    If n = 0 Or Mid$(p, n, 1) = ":" Then n = n + 1        ' "/" and "C:\" keep it
    AppFolder = Left$(p, n)
End Function

' The same word, but for small letters and capitals (A to Z).
Public Function SameWord(A As String, B As String) As Boolean
    Dim i As LongLong, c As Long, d As Long
    If Len(A) <> Len(B) Then Exit Function
    For i = 0 To Len(A) - 1
        c = MemInteger(StrPtr(A) + 2 * i): d = MemInteger(StrPtr(B) + 2 * i)
        If c <> d Then
            c = c Or 32
            If c <> (d Or 32) Or c < 97 Or c > 122 Then Exit Function
        End If
    Next
    SameWord = True
End Function

' Text ends in the letters Tail (small, plain ones), in small letters or capitals. (Without LCase and its tables.)
Public Function EndsIn(Text As String, Tail As String) As Boolean
    Dim i As Long, a As Long, c As Long
    If Len(Text) < Len(Tail) Then Exit Function
    For i = 1 To Len(Tail)
        c = AscW(Mid$(Tail, i))
        a = AscW(Mid$(Text, Len(Text) - Len(Tail) + i))
        If a >= 65 And a <= 90 Then a = a + 32
        If a <> c Then Exit Function
    Next
    EndsIn = True
End Function

' Without its extension; on Linux only ".exe" is one.
Public Function AppExeName() As String
    Dim p As String, n As LongLong
    p = SysExePath()
    AppExeName = Mid$(p, NameStart(p))
    n = InStrRev(AppExeName, ".")
    If n > 0 Then
        If SysPathMark() = "\" Or EndsIn(AppExeName, ".exe") Then AppExeName = Left$(AppExeName, n - 1)
    End If
End Function

' ---------------------------------------------------------------- App.PrevInstance

' Before Main, in a program that uses App.PrevInstance: looks whether another one runs from the same file, and marks this one.
Public Sub AppStart()
    Dim p As String, k As LongLong, a As LongLong, b As LongLong, u As LongLong
    p = SysExePath()
    If SysPathMark() = "\" Then p = LCase$(p)       ' (Windows' names are the same in small letters and capitals)
    ' two numbers of 32 bits made of the path
    a = 2166136261^
    b = 5381
    For k = 1 To Len(p)
        u = AscW(Mid$(p, k, 1)) And 65535
        a = ((a Xor u) * 16777619) And 4294967295^
        b = (b * 33 + u) And 4294967295^
    Next
    If SysMarkInstance("UBE.PrevInstance." & Hex$(a) & "." & Hex$(b)) Then Earlier = 1
End Sub

Public Function AppPrevInstance() As Boolean
    AppPrevInstance = (Earlier <> 0)
End Function

' ---------------------------------------------------------------- the log

Private LogLock As LongLong                        ' one entry at a time
Private LogStarted As Long                         ' StartLogging was called

' LogMode is 1 (off) until the program starts to log, though entries go to the system's log all the time (as VB6).
Public Function LogModeNow() As Long
    LogModeNow = AppNumber(APP_LOGMODE)
End Function

Public Sub LogStart(Target As String, ByVal Mode As Long)
    Dim e As Long, h As LongLong, device As Boolean, path As String
    If (Mode And 15) > 3 Or (Mode And Not 63) <> 0 Then RaiseNumber 380
    If (Mode And 15) = 0 Then Mode = Mode Or 3         ' (vbLogAuto: the system's log)
    If (Mode And 15) = 2 And Target <> "" Then
        path = SysFullPath(Target)
        If path = "" Then RaiseNumber 76
        e = SysFileOpen(path, 2, 0, True, h, device)
        If e = 0 Then
            If (Mode And 16) <> 0 And Not device Then e = SysFileSetSize(h, 0)
            SysFileClose h
        End If
        If e <> 0 Then RaiseNumber OsError(e)
    End If
    AppTextLet APP_LOGPATH, path
    AppNumberLet APP_LOGMODE, Mode And Not 16
    LogStarted = 1
End Sub

Public Sub LogWrite(Text As String, ByVal Kind As Long)
    Dim path As String, mode As Long, who As String, entry As String, word As String, b As LongLong, n As LongLong, h As LongLong
    Dim size As LongLong, device As Boolean, e As Long, done As LongLong
    If Kind <> 1 And Kind <> 2 And Kind <> 4 Then RaiseNumber 380
    mode = LogModeNow() And 15
    If mode = 1 And LogStarted <> 0 Then Exit Sub
    path = AppText(APP_LOGPATH)
    entry = ": Thread ID: " & SysThreadId() & " ,Logged: " & Text
    If path = "" Then SysLogEntry Kind, AppExeName(), "Application " & ProjectTitleText & entry: Exit Sub
    Select Case Kind
    Case 1: word = "Error       "
    Case 2: word = "Warning     "
    Case Else: word = "Information "
    End Select
    b = Utf8Of(word & "Application " & path & entry & vbCrLf, n)
    SysLockEnter LogLock
    e = SysFileOpen(path, 2, 0, True, h, device)
    If e = 0 Then
        If Not device Then e = SysFileSize(h, size) Else size = -1
        If e = 0 Then e = SysFileWrite(h, size, b, n, done)
        SysFileClose h
    End If
    SysLockLeave LogLock
    MemFree b
    If e <> 0 Then RaiseNumber OsError(e)
End Sub

' The message of an error that ends an unattended program: always in the system's log.
Public Sub LogLastWords(Text As String)
    SysLogEntry 1, AppExeName(), "Application " & ProjectTitleText & ": Thread ID: " & SysThreadId() & " ,Logged: MsgBox:  , " & Text
End Sub

' What a box says in a program made for unattended use.
Public Sub LogBox(ByVal Text As String)
    LogWrite Text, 4
End Sub
