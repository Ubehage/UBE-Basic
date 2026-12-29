Attribute VB_Name = "SysInfoWin"
' The Windows side of SysInfo, seen without touching the computer: the messages are sent only to the program's own hidden window.
Option Explicit
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Function FindWindowExW Lib "user32" (ByVal Parent As LongPtr, ByVal After As LongPtr, ByVal Class As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal Process As LongPtr) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetProcessHandleCount Lib "kernel32" (ByVal Process As LongPtr, ByRef Count As Long) As Long
Private Declare Function GetGuiResources Lib "user32" (ByVal Process As LongPtr, ByVal Which As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Into As LongPtr, ByVal From As LongPtr, ByVal Bytes As LongPtr)
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)

Private PerThread mNotes As String
Private mBad As Long, mGood As Long

Public Sub Note(ByVal Text As String)
    mNotes = mNotes & Text & "; "
End Sub

' The hidden window of this thread.
Private Function Hidden() As LongPtr
    Dim c As String
    c = "UBE.SysInfo"
    Do
        Hidden = FindWindowExW(0, Hidden, StrPtr(c), 0)
        If Hidden = 0 Then Exit Function
    Loop Until GetWindowThreadProcessId(Hidden, 0) = GetCurrentThreadId()
End Function

Private Sub Expect(ByVal What As String, ByVal Wanted As String)
    If mNotes = Wanted Then
        mGood = mGood + 1
        Console.WriteLine "ok   " & What & ": " & Wanted
    Else
        mBad = mBad + 1
        Console.WriteLine "BAD  " & What & ": [" & mNotes & "] wanted [" & Wanted & "]"
    End If
    mNotes = ""
End Sub

Private Sub Give(ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr, ByVal Answer As LongPtr, ByVal Wanted As String)
    Dim r As LongPtr
    r = SendMessageW(Hidden(), Msg, W, L)
    If r <> Answer Then Note "answer " & r
    Expect "message " & Msg & " " & W, Wanted
End Sub

Private Sub WaitFor(ByVal Milliseconds As Long)
    Dim i As Long
    For i = 1 To Milliseconds \ 10
        Sleep 10: DoEvents
    Next
End Sub

Sub Main()
    Dim a As Watcher, b As Watcher, d(0 To 63) As Long, t As String, p As LongPtr, n() As Byte, i As Long, h0 As Long, h1 As Long, g0 As Long, g1 As Long
    Console.Show
    Set a = New Watcher
    Expect "nothing yet", ""
    If Hidden() <> 0 Then Note "a window without a SysInfo"
    Expect "no window", ""
    Set a.S = New SysInfo
    If Hidden() = 0 Then Note "no window"
    Expect "a window", ""
    p = VarPtr(d(0))
    Give 536, 0, 0, 1, "PowerQuerySuspend False; "
    Give 536, 4, 0, 1, "PowerSuspend; "
    Give 536, 4, 0, 1, ""
    Give 536, 18, 0, 1, "PowerResume; "
    Give 536, 7, 0, 1, ""
    Give 536, 18, 0, 1, ""
    Give 536, 10, 0, 1, "PowerStatusChanged; "
    a.Deny = True
    Give 536, 0, 0, &H424D5144, "PowerQuerySuspend False; "
    a.Deny = False
    Give 126, 32, 0, 0, "DisplayChanged; "
    Give 21, 0, 0, 0, "SysColorsChanged; "
    WaitFor 150: Expect "colors are the theme too", "ThemeChanged; "
    Give 26, 47, 0, 0, "SettingChanged 47; "
    Give 26, 8193, 0, 0, "SettingChanged 8193; "
    t = "intl"
    Give 26, 0, StrPtr(t), 0, "SettingChanged 0; LocaleChanged; "
    t = "ImmersiveColorSet"
    Give 26, 0, StrPtr(t), 0, "SettingChanged 0; "
    Give 794, 0, 0, 0, "": Give 800, 0, 0, 0, ""
    WaitFor 150: Expect "one event for three", "ThemeChanged; "
    Give 27, 0, 0, 0, "DevModeChanged; "
    Give 29, 0, 0, 0, "FontsChanged; "
    Give 30, 0, 0, 0, "TimeChanged; "
    Give 797, 0, 0, 0, "ClipboardChanged; "
    ' devices
    d(0) = 20: d(1) = 2: d(3) = 32: d(4) = &H70001
    Give 537, 32768, p, 1, "DeviceArrival 2 32  1; "
    Give 537, 32769, p, 1, "DeviceQueryRemove 2 32  1 False; "
    a.Deny = True: Give 537, 32769, p, &H424D5144, "DeviceQueryRemove 2 32  1 False; ": a.Deny = False
    Give 537, 32770, p, 1, "DeviceQueryRemoveFailed 2 32  1; "
    Give 537, 32771, p, 1, "DeviceRemovePending 2 32  1; "
    Give 537, 32772, p, 1, "DeviceRemoveComplete 2 32  1; "
    d(1) = 0: d(3) = 7: d(4) = -5
    Give 537, 32768, p, 1, "DeviceArrival 0 7  -5; "
    d(1) = 1: Give 537, 32768, p, 1, "DeviceArrival 1 7  0; "
    d(1) = 4: Give 537, 32768, p, 1, "DeviceArrival 4 7  -5; "
    t = "COM7" & vbNullChar
    n = t
    For i = 0 To UBound(n): MemPut p + 12 + i, n(i): Next
    d(0) = 80         ' (Windows copies as much as the size says)
    d(1) = 3: Give 537, 32768, p, 1, "DeviceArrival 3 0 COM7 0; "
    d(3) = 0: d(4) = 0: d(5) = 0
    For i = 0 To UBound(n): MemPut p + 28 + i, n(i): Next
    d(1) = 5: Give 537, 32768, p, 1, "DeviceArrival 5 0 COM7 0; "
    n = StrConv("Test:Event" & vbNullChar & "xyz", vbFromUnicode)
    For i = 0 To UBound(n): MemPut p + 12 + i, n(i): Next
    d(1) = 0: Give 537, 65535, p, 1, "DeviceOtherEvent 0 Test:Event True; "
    Give 537, 7, 0, 1, ""
    Give 537, 23, 0, 1, "QueryChangeConfig False; "
    a.Deny = True: Give 537, 23, 0, &H424D5144, "QueryChangeConfig False; ": a.Deny = False
    Give 537, 24, &HFFF00002&, 1, "ConfigChanged 65520 2; "
    Give 537, 25, 0, 1, "ConfigChangeCancelled; "
    ' the session
    Give 689, 7, 1, 0, "SessionLocked; "
    Give 689, 8, 1, 0, "SessionUnlocked; "
    Give 689, 1, 1, 0, "SessionConnected False; "
    Give 689, 2, 1, 0, "SessionDisconnected False; "
    Give 689, 3, 1, 0, "SessionConnected True; "
    Give 689, 4, 1, 0, "SessionDisconnected True; "
    Give 689, 5, 1, 0, ""
    Give 17, 0, 0, 1, "SessionEnding 0 False; "
    Give 17, 0, &H80000000^, 1, "SessionEnding 1 False; "
    Give 17, 0, 1, 1, "SessionEnding 2 False; "
    a.Deny = True: Give 17, 0, 0, 0, "SessionEnding 0 False; ": a.Deny = False
    Give 22, 0, 0, 0, ""
    ' the screen: Windows has told at the start that it is on
    WaitFor 50: Expect "how the screen is now is no event", ""
    For i = 0 To 6: d(i) = 0: Next
    d(4) = 4
    d(5) = 0: Give 536, 32787, p, 1, "MonitorPower False; "
    Give 536, 32787, p, 1, ""
    d(5) = 1: Give 536, 32787, p, 1, "MonitorPower True; "
    d(5) = 2: Give 536, 32787, p, 1, ""
    Give 32769, 0, 0, 0, "KeyboardLayoutChanged; "
    Give 32771, 0, 0, 0, ""
    WaitFor 350: Expect "a route changed, the connections did not", ""
    Give 32770, 0, 0, 0, "LowMemory; "

    ' several objects, in the order they were made; what one says to Cancel the next one sees
    Set b = New Watcher
    b.Label = "b:"
    Set b.S = New SysInfo
    a.Deny = True
    Give 17, 0, 0, 0, "SessionEnding 0 False; b:SessionEnding 0 True; "
    a.Deny = False
    a.DropAt = "TimeChanged"
    Give 30, 0, 0, 0, "TimeChanged; dropped; b:TimeChanged; "
    Give 30, 0, 0, 0, "b:TimeChanged; "
    b.DropAt = "TimeChanged"
    Give 30, 0, 0, 0, "b:TimeChanged; b:dropped; "
    If Hidden() <> 0 Then Note "the window is still there"
    Expect "the last one let go in its event", ""
    Set b.S = New SysInfo: b.DropAt = "": b.Label = ""
    Give 30, 0, 0, 0, "TimeChanged; "

    ' threads
    Dim th As Thread, away As Object
    Set th = CallNew OtherThread()
    th.Wait
    Expect "nothing of the other thread's here", ""
    Set away = th.Result
    Give 30, 0, 0, 0, "TimeChanged; "
    Set away = Nothing                  ' made on a thread that has ended
    Set th = CallNew LetGo(b)          ' another thread lets go of this one's
    th.Wait
    WaitFor 30
    If Hidden() <> 0 Then Note "the window is still there"
    Expect "let go by another thread", ""

    ' leaks
    For i = 0 To 420
        Set b.S = New SysInfo
        DoEvents
        Set b.S = Nothing
        If i = 20 Then WaitFor 500: GetProcessHandleCount GetCurrentProcess(), h0: g0 = GetGuiResources(GetCurrentProcess(), 1)
    Next
    WaitFor 500: GetProcessHandleCount GetCurrentProcess(), h1: g1 = GetGuiResources(GetCurrentProcess(), 1)
    Console.WriteLine "handles " & h0 & " -> " & h1 & ", windows " & g0 & " -> " & g1
    If h1 > h0 + 10 Or g1 > g0 + 2 Then Note "leaks"
    Expect "400 times", ""
    Console.WriteLine mGood & " good, " & mBad & " bad"
    ' WM_ENDSESSION ends a program without forms
    Set b.S = New SysInfo
    Give 17, 0, 0, 1, "SessionEnding 0 False; "
    Open Environ$("TEMP") & "\SysInfoWin.txt" For Output As #1
    Print #1, "written"
    Console.WriteLine "and now it ends, and the file is whole"
    SendMessageW Hidden(), 22, 1, 0
    Console.WriteLine "BAD: still here"
End Sub

Private Sub MemPut(ByVal Address As LongPtr, ByVal Value As Byte)
    CopyMemory Address, VarPtr(Value), 1
End Sub

Private Function OtherThread() As Object
    Dim w As Watcher
    Set w = New Watcher
    Set w.S = New SysInfo
    Give 30, 0, 0, 0, "TimeChanged; "
    Set OtherThread = w.S
End Function

Private Sub LetGo(ByVal W As Watcher)
    Set W.S = Nothing
End Sub
