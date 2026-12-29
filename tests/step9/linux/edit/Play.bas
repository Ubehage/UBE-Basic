Attribute VB_Name = "Play"
Option Explicit
' Runs a script of messages against one control and writes down its state after every step.
' make style ex w h font text | m msg w l | t msg w text | k vk char shift | f 1/0 | d 1/0 | s w h | c on (colors)
Private Declare Function CreateDesktopW Lib "user32" (ByVal Name As LongPtr, ByVal Dev As LongPtr, ByVal Mode As LongPtr, ByVal Flags As Long, ByVal Access As Long, ByVal Sec As LongPtr) As LongPtr
Private Declare Function SetThreadDesktop Lib "user32" (ByVal Desk As LongPtr) As Long
Private Declare Function SetProcessDPIAware Lib "user32" () As Long
Private Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, _
    ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, _
    ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As LongPtr) As LongPtr
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare Function CreateDIBSection Lib "gdi32" (ByVal hDC As LongPtr, ByVal pbmi As LongPtr, ByVal usage As Long, ByVal ppvBits As LongPtr, ByVal hSection As LongPtr, ByVal offset As Long) As LongPtr
Private Declare Function FillRect Lib "user32" (ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal hbr As LongPtr) As Long
Private Declare Function GetSysColorBrush Lib "user32" (ByVal n As Long) As LongPtr
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal n As Long) As LongPtr
Private Declare Function SetTextColor Lib "gdi32" (ByVal hDC As LongPtr, ByVal n As Long) As Long
Private Declare Function SetBkColor Lib "gdi32" (ByVal hDC As LongPtr, ByVal n As Long) As Long
Private Declare Function GdiFlush Lib "gdi32" () As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal s As LongPtr, ByVal x1 As Long, ByVal y1 As Long, ByVal rop As Long) As Long
Private Declare Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function HideCaret Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function ShowCaret Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, ByVal p As LongPtr) As Long
Private Declare Function GetFocus Lib "user32" () As LongPtr
Private Declare Function PeekMessageW Lib "user32" (ByVal m As LongPtr, ByVal h As LongPtr, ByVal a As Long, ByVal b As Long, ByVal r As Long) As Long
Private Declare Function DispatchMessageW Lib "user32" (ByVal m As LongPtr) As LongPtr
Private Declare Function GetCapture Lib "user32" () As LongPtr
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SetKeyboardState Lib "user32" (ByVal Keys As LongPtr) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

Public PlayWnd As LongLong                ' the control
Public PlayTold As String
Private mOurs As Boolean
Private mQuiet As Boolean
Public PlayPrint As Boolean               ' pictures too
Public PlayScreen As Boolean              ' and what stands in the window itself
Private mTop As LongLong
Private mHost As LongLong
Private mFonts(0 To 7) As LongLong
Private mColors As Boolean
Private mBrush As LongLong
Private mW As Long, mH As Long, mDc As LongLong, mBits As LongLong, mBmp As LongLong

Public Sub PlayStart()
    Dim d As LongLong
    Console.Show
    EditPretend = True: EditPretended = "clip"
    d = CreateDesktopW(StrPtr("UbeBench" & GetCurrentProcessId()), 0, 0, 0, &H10000000, 0)
    If d = 0 Or SetThreadDesktop(d) = 0 Then Console.WriteLine "no desktop of its own " & d & " " & Err.LastDllError: End
    SetProcessDPIAware
    Register "Play.Host", AddressOf PlayHost
    Register "UBE.Edit", AddressOf EditProc
    mTop = CreateWindowExW(0, StrPtr("Play.Host"), StrPtr("bench"), &H90000000, 0, 0, 1000, 700, 0, 0, SysInstance(), 0)
    mHost = CreateWindowExW(0, StrPtr("Play.Host"), 0, &H50000000, 0, 0, 900, 600, mTop, 0, SysInstance(), 0)
    mFonts(1) = ProbeW.CreateFontW(-11, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("MS Sans Serif"))
    mFonts(2) = ProbeW.CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr("Segoe UI"))
    mFonts(3) = ProbeW.CreateFontW(-16, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr("Arial"))
    mFonts(4) = ProbeW.CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr("Courier New"))
    mFonts(5) = ProbeW.CreateFontW(-24, 0, 0, 0, 400, 1, 0, 0, 1, 0, 0, 0, 0, StrPtr("Times New Roman"))
    mFonts(6) = ProbeW.CreateFontW(-11, 0, 0, 0, 700, 0, 1, 0, 1, 0, 0, 0, 0, StrPtr("Tahoma"))
    mFonts(7) = ProbeW.CreateFontW(-13, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, StrPtr("Fixedsys"))
End Sub

Private Function PlayHost(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Select Case Msg
    Case 273: If hWnd = mHost Then PlayTold = PlayTold & " " & Hex$((W \ 65536) And 65535)
    Case &H133, &H138
        If mColors Then
            If mBrush = 0 Then mBrush = CreateSolidBrush(&HC0FFC0)
            SetTextColor W, &HFF&: SetBkColor W, IIf(Msg = &H133, &HC0FFC0, &HFFE0C0)
            PlayHost = mBrush
            Exit Function
        End If
    End Select
    PlayHost = DefWindowProcW(hWnd, Msg, W, L)
End Function

Private Function Word(ByRef s As String) As String
    Dim i As Long
    i = InStr(s, " ")
    If i = 0 Then Word = s: s = "": Exit Function
    Word = Left$(s, i - 1): s = Mid$(s, i + 1)
End Function

Private Function Plain(ByVal s As String) As String
    Dim i As Long, r As String, c As String
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "\" Then
            i = i + 1: c = Mid$(s, i, 1)
            Select Case c
            Case "r": c = vbCr
            Case "n": c = vbLf
            Case "t": c = vbTab
            Case "u": c = ChrW$(CLng("&H" & Mid$(s, i + 1, 4))): i = i + 4
            Case "x": c = Mid$(s, i + 1, 1): r = r & String$(CLng(Mid$(s, i + 2, 5)), c): i = i + 6: c = ""
            End Select
        End If
        r = r & c: i = i + 1
    Loop
    Plain = r
End Function

Public Function Shown(ByVal s As String) As String
    Dim i As Long, c As Long
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And 65535
        Select Case c
        Case 13: Shown = Shown & "\r"
        Case 10: Shown = Shown & "\n"
        Case 9: Shown = Shown & "\t"
        Case 92: Shown = Shown & "\\"
        Case 32 To 126: Shown = Shown & ChrW$(c)
        Case Else: Shown = Shown & "\u" & Right$("000" & Hex$(c), 4)
        End Select
    Next
End Function

Private Sub Hold(ByVal Shift As Long)
    Dim keys(0 To 255) As Byte
    If Shift And 1 Then keys(16) = 128: keys(160) = 128
    If Shift And 2 Then keys(17) = 128: keys(162) = 128
    If Shift And 4 Then keys(18) = 128: keys(164) = 128
    SetKeyboardState VarPtr(keys(0))
End Sub

Private Function Num(ByVal s As String) As LongLong
    Num = CLngLng(s)
End Function

' The real clipboard is never touched: no key and no message that cuts, copies or pastes.
Private Function UsesClipboard(ByVal Msg As Long, ByVal W As LongLong, ByVal Shift As Long) As Boolean
    If mOurs And EditPretend And EditPretended <> "clip" Then Exit Function
    Select Case Msg
    Case &H300 To &H302, &H7B, &H205: UsesClipboard = True                       ' WM_CUT, WM_COPY, WM_PASTE, WM_CONTEXTMENU, WM_RBUTTONUP
    Case &H102: UsesClipboard = W = 3 Or W = 22 Or W = 24                 ' Ctrl+C, V, X
    Case &H100, &H104: UsesClipboard = W = 45 Or (W = 46 And Shift <> 0)  ' Ins, Shift+Del
    End Select
End Function

Public Function PlayExtent(ByVal Font As LongLong, ByVal Text As String) As Long
    Dim p(0 To 1) As Long, dc As LongLong
    dc = ProbeW.GetDC(0)
    ProbeW.SelectObject dc, Font
    ProbeW.GetTextExtentPoint32W dc, StrPtr(Text), Len(Text), VarPtr(p(0))
    ProbeW.ReleaseDC 0, dc
    PlayExtent = p(0)
End Function

Private Function Extent(ByVal Font As Long, ByVal Text As String) As Long
    Dim p(0 To 1) As Long, dc As LongLong
    dc = ProbeW.GetDC(0)
    ProbeW.SelectObject dc, mFonts(Font)
    ProbeW.GetTextExtentPoint32W dc, StrPtr(Text), Len(Text), VarPtr(p(0))
    ProbeW.ReleaseDC 0, dc
    Extent = p(0)
End Function

' A step without looking at the state.
Public Sub PlayQuiet(ByVal Class As String, ByVal Line As String)
    mQuiet = True
    PlayStep Class, Line
    mQuiet = False
End Sub

' One step; the answer and the state after it.
Public Function PlayStep(ByVal Class As String, ByVal Line As String) As String
    Dim kind As String, r As LongLong, a As LongLong, b As LongLong, s As String, n As Long, p(0 To 1) As LongLong, q(0 To 19) As Long
    PlayTold = ""
    mOurs = Class = "UBE.Edit"
    s = Line
    kind = Word(s)
    Select Case kind
    Case "make"
        If PlayWnd <> 0 Then DestroyWindow PlayWnd: PlayWnd = 0: PlayTold = ""
        ReleaseCapture: mColors = False: ProbeW.SetFocus mTop
        a = CLng("&H" & Word(s)): b = CLng("&H" & Word(s))
        p(0) = Num(Word(s)): p(1) = Num(Word(s)): n = Num(Word(s))
        s = Plain(s)
        PlayWnd = CreateWindowExW(b, StrPtr(Class), StrPtr(s), a Or &H50000000, 10, 10, p(0), p(1), mHost, 77, SysInstance(), 0)
        If PlayWnd = 0 Then PlayStep = "no window": Exit Function
        If n > 0 Then ProbeW.SendMessageW PlayWnd, 48, mFonts(n), 0
    Case "m", "mp"
        n = CLng("&H" & Word(s)): a = Num(Word(s)): b = Num(Word(s))
        If n = 48 Then a = mFonts(a)
        If UsesClipboard(n, a, 1) Then PlayStep = "refused": Exit Function
        r = ProbeW.SendMessageW(PlayWnd, n, a, b)
        If n = 48 Then UpdateWindow PlayWnd
    Case "l"                              ' a message with a list of numbers: l msg w n n n ... (a RECT, tab stops); without numbers L is 0
        n = CLng("&H" & Word(s)): a = Num(Word(s))
        Do While s <> "": q(b) = Num(Word(s)): b = b + 1: Loop
        r = ProbeW.SendMessageW(PlayWnd, n, a, IIf(b = 0, 0, VarPtr(q(0))))
    Case "clip"                           ' the pretended clipboard, for ours only
        EditPretended = Plain(s)
    Case "b"                              ' EM_SETSEL, but not between CR and LF
        a = Apart(Num(Word(s))): b = Apart(Num(s))
        r = ProbeW.SendMessageW(PlayWnd, 177, a, b)
    Case "t"
        n = CLng("&H" & Word(s)): a = Num(Word(s)): s = Plain(s)
        r = ProbeW.SendMessageW(PlayWnd, n, a, StrPtr(s & ""))
    Case "k"
        n = Num(Word(s)): a = Num(Word(s))
        b = Num(Word(s))
        If UsesClipboard(256, n, b) Or UsesClipboard(258, a, b) Then PlayStep = "refused": Exit Function
        Hold b
        r = ProbeW.SendMessageW(PlayWnd, 256, n, 1)
        If a <> 0 Then r = r * 10 + ProbeW.SendMessageW(PlayWnd, 258, a, 1)
        ProbeW.SendMessageW PlayWnd, 257, n, &HC0000001^
        Hold 0
    Case "h": Hold Num(s)
    Case "f": If s = "1" Then ProbeW.SetFocus PlayWnd Else ProbeW.SetFocus mTop
    Case "d": ProbeW.EnableWindow PlayWnd, Num(s)
    Case "s": a = Num(Word(s)): ProbeW.SetWindowPos PlayWnd, 0, 0, 0, a, Num(s), 22: UpdateWindow PlayWnd
    Case "x": r = Extent(Num(Word(s)), Plain(s))
    Case "tick": r = ProbeW.SendMessageW(PlayWnd, IIf(Class = "EDIT", &H118, &H113), Num(s), 0)
    Case "w": Pump Num(s)
    Case "c": mColors = (s = "1"): Win32.InvalidateRect PlayWnd, 0, 1
    End Select
    If mQuiet Then Exit Function
    PlayStep = r & " | " & State() & IIf(mOurs And EditPretended <> "clip", " clip " & Shown(EditPretended), "")
End Function

Private Function Apart(ByVal At As Long) As Long
    Apart = At
    If At > 0 Then If Mid$(TextOfIt(), At, 2) = vbCrLf Then Apart = At - 1
    If Apart > 1 Then If Mid$(TextOfIt(), At - 1, 2) = vbCr & vbCr Then Apart = At - 2
End Function

Private Sub Pump(ByVal Ms As Long)
    Dim t As Double, msg(0 To 7) As LongLong
    t = Timer
    Do While Timer < t + Ms / 1000
        Do While PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) <> 0
            If (MemLong(VarPtr(msg(1))) And &HFFFF&) <> 15 Then PlayTold = PlayTold & " <" & CLng((Timer - t) * 1000) & ":" & ProbeW.SendMessageW(PlayWnd, &HCE, 0, 0) & ":" & Hex$(MemLong(VarPtr(msg(1)))) & " " & msg(2) & ">"
            DispatchMessageW VarPtr(msg(0))
        Loop
    Loop
End Sub

Public Function TextOfIt() As String
    Dim n As Long
    n = ProbeW.SendMessageW(PlayWnd, 14, 0, 0)
    TextOfIt = String$(n + 1, "*")
    n = ProbeW.SendMessageW(PlayWnd, 13, n + 1, StrPtr(TextOfIt))
    TextOfIt = Left$(TextOfIt, n)
End Function

Private Function Place(ByVal At As Long) As String
    Dim r As LongLong
    r = ProbeW.SendMessageW(PlayWnd, &HD6, At, 0)
    If r = -1 Then Place = "-": Exit Function
    Place = LowInt(r) & ":" & LowInt((r And &HFFFFFFFF^) \ 65536)
End Function

Private Function LowInt(ByVal n As LongLong) As Long
    n = n And 65535
    If n > 32767 Then n = n - 65536
    LowInt = n
End Function

Public Function State() As String
    Dim a As Long, b As Long, r As LongLong, s As String, h As LongLong
    h = PlayWnd
    r = ProbeW.SendMessageW(h, &HB0, VarPtr(a), VarPtr(b))
    s = "sel " & a & "-" & b & " len " & ProbeW.SendMessageW(h, 14, 0, 0) & " lines " & ProbeW.SendMessageW(h, &HBA, 0, 0) & " first " & ProbeW.SendMessageW(h, &HCE, 0, 0)
    s = s & " mod " & ProbeW.SendMessageW(h, &HB8, 0, 0) & " undo " & ProbeW.SendMessageW(h, &HC6, 0, 0) & " told" & PlayTold
    s = s & " V " & Bar(h, 1) & " H " & Bar(h, 0)
    s = s & " caret " & IIf(GetFocus() = h, Caret(), "") & IIf(GetCapture() = h, " cap", "")
    s = s & " " & Rc(h)
    If PlayPrint Then s = s & " pic " & Hex$(Picture(False))
    If PlayScreen Then s = s & " scr " & Hex$(Picture(True))
    s = s & " zero " & Place(0) & "," & Place(a) & "," & Place(ProbeW.SendMessageW(h, 14, 0, 0) - 1)
    s = s & " starts"
    For a = 0 To 11
        r = ProbeW.SendMessageW(h, &HBB, a, 0)
        If r < 0 Then Exit For
        s = s & " " & r
    Next
    State = s & " limit " & Hex$(ProbeW.SendMessageW(h, &HD5, 0, 0)) & " text " & Shown(TextOfIt())
End Function

' Any window as WM_PRINT gives it, as a file.
Public Sub ShotOf(ByVal hWnd As LongLong, ByVal File As String)
    Dim old As LongLong
    old = PlayWnd: PlayWnd = hWnd
    Picture False
    PictureSave File
    PlayWnd = old
End Sub

' The control's pixels: as WM_PRINT gives them, or those that stand in its window. The answer is a sum of them.
Public Function Picture(ByVal Screen As Boolean) As LongLong
    Dim h(0 To 9) As Long, r(0 To 3) As Long, i As LongLong, x As LongLong, dc As LongLong
    ProbeW.GetWindowRect PlayWnd, VarPtr(r(0))
    r(2) = r(2) - r(0): r(3) = r(3) - r(1): r(0) = 0: r(1) = 0
    If Screen Then ProbeW.GetClientRect PlayWnd, VarPtr(r(0))
    If r(2) <> mW Or r(3) <> mH Then
        If mDc <> 0 Then DeleteDC mDc: DeleteObject mBmp
        mW = r(2): mH = r(3)
        h(0) = 40: h(1) = mW: h(2) = -mH: h(3) = &H200001
        mDc = CreateCompatibleDC(0)
        mBmp = CreateDIBSection(mDc, VarPtr(h(0)), 0, VarPtr(mBits), 0, 0)
        ProbeW.SelectObject mDc, mBmp
    End If
    If Screen Then
        UpdateWindow PlayWnd
        HideCaret PlayWnd
        dc = ProbeW.GetDC(PlayWnd)
        BitBlt mDc, 0, 0, mW, mH, dc, 0, 0, &HCC0020
        ProbeW.ReleaseDC PlayWnd, dc
        ShowCaret PlayWnd
    Else
        FillRect mDc, VarPtr(r(0)), GetSysColorBrush(15)
        ProbeW.SendMessageW PlayWnd, 791, mDc, 30
    End If
    GdiFlush
    If Not Screen Then HideBars
    For i = 0 To CLngLng(mW) * mH - 1
        x = ((x And &H3FFFFFFFFFF^) * 31 + (MemLong(mBits + i * 4) And &HFFFFFF)) Xor (x \ 4398046511104^)
    Next
    Picture = x And &HFFFFFFFFFF^
End Function

' Without the scroll bars: Windows' own fade in and out.
Private Sub HideBars()
    Dim r(0 To 3) As Long, p(0 To 1) As Long, q(0 To 3) As Long
    ProbeW.GetWindowRect PlayWnd, VarPtr(q(0))
    ClientToScreen PlayWnd, VarPtr(p(0))
    ProbeW.GetClientRect PlayWnd, VarPtr(r(0))
    p(0) = p(0) - q(0) + r(2): p(1) = p(1) - q(1) + r(3)
    r(0) = p(0): r(1) = 0: r(2) = mW: r(3) = mH
    If mW - p(0) > 9 Then FillRect mDc, VarPtr(r(0)), GetSysColorBrush(15)
    r(0) = 0: r(1) = p(1)
    If mH - p(1) > 9 Then FillRect mDc, VarPtr(r(0)), GetSysColorBrush(15)
End Sub

' The last picture as a file.
Public Sub PictureSave(ByVal File As String)
    Dim b() As Byte, n As LongLong, f As Integer
    n = mW * 4& * mH
    If n = 0 Then Exit Sub
    ReDim b(0 To 53 + n)
    MemInteger(VarPtr(b(0))) = &H4D42: MemLong(VarPtr(b(0)) + 2) = 54 + n: MemLong(VarPtr(b(0)) + 10) = 54
    MemLong(VarPtr(b(0)) + 14) = 40: MemLong(VarPtr(b(0)) + 18) = mW: MemLong(VarPtr(b(0)) + 22) = -mH: MemLong(VarPtr(b(0)) + 26) = &H200001
    MemCopy VarPtr(b(0)) + 54, mBits, n
    f = FreeFile
    If Dir$(File) <> "" Then Kill File
    Open File For Binary Access Write As #f
    Put #f, , b
    Close #f
End Sub
