Attribute VB_Name = "Bench"
' Compares a window procedure of ours with Windows' own control: same messages to both, then the pixels, the answers and what the parent
' was told. Everything happens on a desktop of its own that nobody sees.
Option Explicit

Private Declare Function CreateDesktopW Lib "user32" (ByVal Name As LongPtr, ByVal Dev As LongPtr, ByVal Mode As LongPtr, ByVal Flags As Long, ByVal Access As Long, ByVal Sec As LongPtr) As LongPtr
Private Declare Function SetThreadDesktop Lib "user32" (ByVal Desk As LongPtr) As Long
Private Declare Function SetKeyboardState Lib "user32" (ByVal Keys As LongPtr) As Long
Private Declare Function GetKeyboardState Lib "user32" (ByVal Keys As LongPtr) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long

Public BenchFont As LongLong              ' WM_SETFONT for every control: MS Sans Serif 8.25
Public BenchTop As LongLong               ' the window that all stand in
Public BenchHost(0 To 1) As LongLong      ' 0 the parent of Windows' control, 1 of ours
Public BenchBox(0 To 1) As LongLong       ' the two controls
Public BenchLog(0 To 1) As String         ' what the parent was told since the last look
Public BenchColors As Long              ' above 0: the parents answer WM_CTLCOLOR... with colors of their own, and write down which came
Public BenchFocused As Boolean           ' BenchLook gives each the focus while it is drawn
Public BenchTimes As Boolean
Public BenchSnap As Boolean              ' the log of a scroll message has the picture of the bar
Public BenchObey As Boolean              ' the parents move a scroll bar as it asks
Public BenchQuiet As Boolean              ' only failures are said
Private mFolder As String
Private mBad As Long
Private mSeen As Long
Private mDc(0 To 1) As LongLong
Private mBits(0 To 1) As LongLong
Private mBmp(0 To 1) As LongLong
Private mW As Long
Private mH As Long

Private Sub Say(ByVal Text As String)
    Debug.Print Text
    Print #9, Text
End Sub

' Report: the file for the results. First of all, before any other window is made.
Public Sub BenchStart(ByVal Report As String)
    Dim d As LongLong
    Open Report For Output As #9
    mFolder = Left$(Report, InStrRev(Report, "/"))
    d = CreateDesktopW(StrPtr("UbeBench" & GetCurrentProcessId()), 0, 0, 0, &H10000000, 0)
    If d = 0 Or SetThreadDesktop(d) = 0 Then Say "no desktop of its own": End
    Register "Bench.Host", AddressOf HostProc
    BenchTop = Win32.CreateWindowExW(0, StrPtr("Bench.Host"), StrPtr("bench"), &H90000000, 0, 0, 1000, 700, 0, 0, SysInstance(), 0)
    BenchHost(0) = Win32.CreateWindowExW(0, StrPtr("Bench.Host"), 0, &H50000000, 0, 0, 480, 600, BenchTop, 0, SysInstance(), 0)
    BenchHost(1) = Win32.CreateWindowExW(0, StrPtr("Bench.Host"), 0, &H50000000, 500, 0, 480, 600, BenchTop, 0, SysInstance(), 0)
    SetForegroundWindow BenchTop
    BenchFont = Win32.CreateFontW(-11, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("MS Sans Serif"))
End Sub

' Makes one of our classes known. Style: CS_DBLCLKS and what else Windows' class has.
Public Sub Register(ByVal Name As String, ByVal Proc As LongLong)
    Dim wc(0 To 9) As LongLong            ' WNDCLASSEXW
    MemLong(VarPtr(wc(0))) = 80
    MemLong(VarPtr(wc(0)) + 4) = 8
    wc(1) = Proc
    MemLong(VarPtr(wc(2)) + 4) = 8        ' cbWndExtra
    wc(3) = SysInstance()
    wc(5) = Win32.LoadCursorW(0, 32512)
    wc(8) = StrPtr(Name)
    Win32.RegisterClassExW VarPtr(wc(0))
End Sub

' Does what a program does with a scroll bar.
Private Sub Obey(ByVal hWnd As LongLong, ByVal Code As Long)
    Dim i(0 To 6) As Long, v As LongLong
    i(0) = 28: i(1) = 23
    Win32.SendMessageW hWnd, 234, 0, VarPtr(i(0))
    v = i(5)
    Select Case Code
    Case 0: v = v - 1
    Case 1: v = v + 1
    Case 2: v = v - i(4)
    Case 3: v = v + i(4)
    Case 4, 5: v = i(6)
    Case 6: v = i(2)
    Case 7: v = i(3)
    Case Else: Exit Sub
    End Select
    If v < i(2) Then v = i(2)
    If v > i(3) Then v = i(3)
    i(1) = 4: i(5) = v
    Win32.SendMessageW hWnd, 233, 1, VarPtr(i(0))
End Sub

' The parents: they write down WM_COMMAND, WM_HSCROLL, WM_VSCROLL, WM_DRAWITEM, WM_CTLCOLOR... and answer as Windows does.
Private Function HostProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim k As Long
    If hWnd = BenchHost(1) Then k = 1
    Select Case Msg
    Case 273: BenchLog(k) = BenchLog(k) & " command(" & ((W \ 65536) And 65535) & ")"
    Case 276, 277
        BenchLog(k) = BenchLog(k) & IIf(Msg = 276, " h(", " v(") & (W And 65535) & "," & ((W \ 65536) And 65535) & ")" & IIf(L = BenchBox(k), "", "L" & L)
        If BenchTimes Then BenchLog(k) = BenchLog(k) & "@" & ProbeTime() Mod 100000
        If BenchSnap Then If (W And 65535) <> 8 Then BenchLog(k) = BenchLog(k) & "#" & ProbeSeen(k)
        If BenchObey Then Obey L, W And 65535
    Case 43: BenchLog(k) = BenchLog(k) & " draw(" & MemLong(L + 8) & "," & MemLong(L + 12) & "," & Hex$(MemLong(L + 16)) & ")"
    Case 306 To 312
        If BenchColors > 0 Then
            If InStr(BenchLog(k), " color(" & Msg) = 0 Then BenchLog(k) = BenchLog(k) & " color(" & Msg & ")"
            Win32.SetTextColor W, &HFF
            Win32.SetBkColor W, &HFF00&
            HostProc = Win32.GetSysColorBrush(24)
            Exit Function
        End If
    Case 78: BenchLog(k) = BenchLog(k) & " notify(" & MemLong(L + 16) & ")"
    End Select
    HostProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

' Both controls, in their parents at 10, 10. (An old pair is destroyed.)
Public Sub BenchPair(ByVal Class As String, ByVal Ours As String, ByVal Style As Long, ByVal ExStyle As Long, ByVal Text As String, _
    ByVal Wide As Long, ByVal High As Long)
    Dim k As Long, kind As String
    For k = 0 To 1
        If k = 0 Then kind = Class Else kind = Ours
        If BenchBox(k) <> 0 Then Win32.DestroyWindow BenchBox(k)
        BenchBox(k) = Win32.CreateWindowExW(ExStyle, StrPtr(kind), StrPtr(Text), Style Or &H50000000, 10, 10, Wide, High, _
            BenchHost(k), 77, SysInstance(), 0)
        If BenchBox(k) = 0 Then Say "FAIL no window of " & kind: mBad = mBad + 1
        Win32.SendMessageW BenchBox(k), 48, BenchFont, 0
        BenchLog(k) = ""
    Next
End Sub

' The same message to both: the two answers must be the same.
Public Function Both(ByVal What As String, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong) As LongLong
    Dim r(0 To 1) As LongLong, k As Long
    For k = 0 To 1: r(k) = Win32.SendMessageW(BenchBox(k), Msg, W, L): Next
    BenchCheck What & " answer", CStr(r(0)), CStr(r(1))
    Both = r(0)
End Function

' A key goes down and up on both, with the character it gives (0: none). Shift: 1 Shift, 2 Ctrl, 4 Alt.
Public Sub BothKey(ByVal Key As Long, Optional ByVal Char As Long, Optional ByVal Shift As Long)
    Dim k As Long
    HoldKeys Shift
    For k = 0 To 1
        Win32.SetFocus BenchBox(k)
        Win32.SendMessageW BenchBox(k), 256, Key, 1
        If Char <> 0 Then Win32.SendMessageW BenchBox(k), 258, Char, 1
        Win32.SendMessageW BenchBox(k), 257, Key, &HC0000001^
        Win32.SetFocus BenchTop
    Next
    HoldKeys 0
End Sub

Public Sub HoldKeys(ByVal Shift As Long)
    Dim keys(0 To 255) As Byte
    If Shift And 1 Then keys(16) = 128: keys(160) = 128
    If Shift And 2 Then keys(17) = 128: keys(162) = 128
    If Shift And 8 Then keys(1) = 128
    If Shift And 4 Then keys(18) = 128: keys(164) = 128
    SetKeyboardState VarPtr(keys(0))
End Sub

' Compares two answers. True: they are the same.
Public Function BenchCheck(ByVal What As String, ByVal Theirs As String, ByVal Ours As String) As Boolean
    mSeen = mSeen + 1
    BenchCheck = (Theirs = Ours)
    If Theirs = Ours Then
        If Not BenchQuiet Then Say "ok   " & What & ": " & Left$(Ours, 200)
    Else
        mBad = mBad + 1
        Say "FAIL " & What & ": Windows " & Left$(Theirs, 6000) & " | ours " & Left$(Ours, 6000)
    End If
End Function

' What the parents were told since the last time must be the same.
Public Sub BenchTold(ByVal What As String)
    BenchCheck What & " told", BenchLog(0), BenchLog(1)
    BenchLog(0) = "": BenchLog(1) = ""
End Sub

' A picture of each control, with border and all in it, must have the same pixels. File: where both go as one picture (.bmp), "" for only when they differ
' (then Name.bmp in the folder of the report).
Public Sub BenchLook(ByVal What As String, Optional ByVal File As String)
    Dim r(0 To 3) As Long, k As Long, x As Long, y As Long, n As Long, first As String, a As Long, b As Long
    Win32.GetWindowRect BenchBox(0), VarPtr(r(0))
    MakeSheets r(2) - r(0) + 8, r(3) - r(1) + 8
    For k = 0 To 1
        r(0) = 0: r(1) = 0: r(2) = mW: r(3) = mH
        Win32.FillRect mDc(k), VarPtr(r(0)), Win32.GetSysColorBrush(15)
        If BenchFocused Then Win32.SetFocus BenchBox(k)
        Win32.SendMessageW BenchBox(k), 791, mDc(k), 30            ' WM_PRINT: non-client, client, background, children
        If BenchFocused Then Win32.SetFocus BenchTop
    Next
    Win32.GdiFlush
    For y = 0 To mH - 1
        For x = 0 To mW - 1
            a = MemLong(mBits(0) + (y * CLngLng(mW) + x) * 4) And &HFFFFFF
            b = MemLong(mBits(1) + (y * CLngLng(mW) + x) * 4) And &HFFFFFF
            If a <> b Then
                n = n + 1
                If n <= 4 Then first = first & " (" & x & "," & y & " " & Hex$(a) & "/" & Hex$(b) & ")"
            End If
        Next
    Next
    BenchCheck What & " pixels that differ", "0", n & first
    If n > 0 And File = "" Then File = mFolder & "differ-" & mBad & ".bmp"
    If File <> "" Then SaveSheets File
End Sub

Private Sub MakeSheets(ByVal Wide As Long, ByVal High As Long)
    Dim h(0 To 9) As Long, k As Long
    If Wide = mW And High = mH Then Exit Sub
    For k = 0 To 1
        If mDc(k) <> 0 Then Win32.DeleteDC mDc(k): Win32.DeleteObject mBmp(k)
        h(0) = 40: h(1) = Wide: h(2) = -High: h(3) = &H200001
        mDc(k) = Win32.CreateCompatibleDC(0)
        mBmp(k) = Win32.CreateDIBSection(mDc(k), VarPtr(h(0)), 0, VarPtr(mBits(k)), 0, 0)
        Win32.SelectObject mDc(k), mBmp(k)
    Next
    mW = Wide: mH = High
End Sub

' Both pictures, Windows' at the left, as a file of 32 bits.
Private Sub SaveSheets(ByVal File As String)
    Dim b() As Byte, y As Long, k As Long, f As Integer, n As LongLong
    n = mW * 2& * mH * 4&
    ReDim b(0 To 53 + n)
    MemInteger(VarPtr(b(0))) = &H4D42: MemLong(VarPtr(b(0)) + 2) = 54 + n: MemLong(VarPtr(b(0)) + 10) = 54
    MemLong(VarPtr(b(0)) + 14) = 40: MemLong(VarPtr(b(0)) + 18) = mW * 2: MemLong(VarPtr(b(0)) + 22) = -mH: MemLong(VarPtr(b(0)) + 26) = &H200001
    For y = 0 To mH - 1
        For k = 0 To 1
            MemCopy VarPtr(b(0)) + 54 + (y * 2 + k) * CLngLng(mW) * 4, mBits(k) + y * CLngLng(mW) * 4, mW * 4&
        Next
    Next
    f = FreeFile
    Open File For Binary Access Write As #f
    Put #f, , b
    Close #f
End Sub

Public Sub BenchEnd()
    Say mSeen & " compared, " & mBad & " failed"
    Close #9
End Sub
