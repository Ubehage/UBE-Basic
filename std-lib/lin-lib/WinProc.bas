Attribute VB_Name = "WinProc"
' What every window does with a message that nobody else wants (DefWindowProc).
Option Explicit

Public Function PlainProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal A As LongPtr, ByVal B As LongPtr) As LongPtr
    Dim w As WinData, r(0 To 3) As Long, p As WinData, s As String, n As LongLong, i As Long
    Set w = WinOf(hWnd)
    If w Is Nothing Then Exit Function
    Select Case Msg
    Case 129: PlainProc = 1                                               ' WM_NCCREATE
    Case 131                                                              ' WM_NCCALCSIZE
        If (w.Style And &H20000000) <> 0 And (w.Style And &HC00000) = &HC00000 Then
            MemLong(B + 8) = MemLong(B): MemLong(B + 12) = MemLong(B + 4)
        Else
            Around w, w.Style, w.ExStyle, w.Managed, r
            i = MemLong(B + 8) - MemLong(B)
            If HasBar(w) Then r(1) = r(1) + CallProc(BarProc, hWnd, BAR_HIGH, i - r(0) - r(2), 0)
            MemLong(B) = MemLong(B) + r(0): MemLong(B + 4) = MemLong(B + 4) + r(1)
            MemLong(B + 8) = MemLong(B + 8) - r(2): MemLong(B + 12) = MemLong(B + 12) - r(3)
            If MemLong(B + 8) < MemLong(B) Then MemLong(B + 8) = MemLong(B)
            If MemLong(B + 12) < MemLong(B + 4) Then MemLong(B + 12) = MemLong(B + 4)
        End If
    Case 130                                                              ' WM_NCDESTROY
        Frames.FrameGone hWnd
    Case 134                                                              ' WM_NCACTIVATE: the menu bar is pale while another window is active
        If HasBar(w) Then FrameAgain w
        PlainProc = 1
    Case 12                                                               ' WM_SETTEXT
        w.Text = Win32.Utf16At(B)
        If w.IsTop Then XTitle w Else If (w.Style And &HC00000) = &HC00000 Then FrameAgain w
        PlainProc = 1
    Case 13                                                               ' WM_GETTEXT
        If A > 0 Then
            n = Len(w.Text)
            If n > A - 1 Then n = A - 1
            If n > 0 Then MemCopy B, StrPtr(w.Text), n * 2
            MemInteger(B + n * 2) = 0
            PlainProc = n
        End If
    Case 14: PlainProc = Len(w.Text)                                      ' WM_GETTEXTLENGTH
    Case 16: CloseWindow hWnd                                             ' WM_CLOSE
    Case 17, 19: PlainProc = 1                                            ' WM_QUERYENDSESSION, WM_QUERYOPEN
    Case 15                                                               ' WM_PAINT
        Dim ps(0 To 8) As LongLong
        Win32.BeginPaint hWnd, VarPtr(ps(0))
        Win32.EndPaint hWnd, VarPtr(ps(0))
    Case 20                                                               ' WM_ERASEBKGND
        If w.Kind.Brush <> 0 Then
            PutRect r, w
            Win32.FillRect A, VarPtr(r(0)), BrushOf(w.Kind.Brush)
            PlainProc = 1
        End If
    Case 11                                                               ' WM_SETREDRAW
        w.NoDraw = (A = 0)
    Case 70: Changing w, B                                                ' WM_WINDOWPOSCHANGING
    Case 71                                                               ' WM_WINDOWPOSCHANGED
        n = MemLong(B + 32)
        If (n And 4096) = 0 Then TellPlace w
        If w.Handle <> 0 And (n And 2048) = 0 Then TellSize w
    Case 132: PlainProc = HitTest(w, PlaceIn(B, 0), PlaceIn(B, 16))         ' WM_NCHITTEST
    Case 133                                                              ' WM_NCPAINT
        DrawFrame w
    Case 134                                                              ' WM_NCACTIVATE
        If (w.Style And &H40C00000) = &H40C00000 Then FrameAgain w
        PlainProc = 1
    Case 31                                                               ' WM_CANCELMODE
        If CaptureWnd = hWnd Then LetGo
    Case 6                                                                ' WM_ACTIVATE
        If (A And 65535) <> 0 And (w.Style And &H20000000) = 0 Then FocusOn hWnd, True
    Case 32                                                               ' WM_SETCURSOR
        If Not w.IsTop Then If SendTo(WinOf(w.Parent), 32, A, B) <> 0 Then PlainProc = 1: Exit Function
        If A = hWnd Then PlainProc = ShowPointer(w, B)
    Case 33                                                               ' WM_MOUSEACTIVATE
        If Not w.IsTop Then PlainProc = SendTo(WinOf(w.Parent), 33, A, B)
        If PlainProc = 0 Then PlainProc = 1
    Case 160 To 168                                                       ' the mouse outside the client area
        FrameMouse w, Msg, A, B
    Case 512, 514, 533, 275                                               ' a held scroll bar: WM_MOUSEMOVE, WM_LBUTTONUP, WM_CAPTURECHANGED, WM_TIMER
        Frames.FrameMouse hWnd, Msg, A, B
    Case 517                                                              ' WM_RBUTTONUP
        r(0) = PlaceIn(B, 0): r(1) = PlaceIn(B, 16)
        Win32.ClientToScreen hWnd, VarPtr(r(0))
        SendTo w, 123, hWnd, TwoWords(r(0), r(1))                         ' WM_CONTEXTMENU
    Case 257: If A = 93 Then SendTo w, 123, hWnd, -1                      ' WM_KEYUP: the menu key
    Case 524                                                              ' WM_XBUTTONUP: back, forward, from the mouse
        SendTo w, 793, hWnd, (((A \ 65536) And 3) Or &H8000&) * 65536 + (A And 65535)
    Case 77                                                               ' WM_KEYF1 (F1 went down): WM_HELP, with a HELPINFO
        Dim h(0 To 4) As LongLong
        h(0) = 40 + 4294967296^: h(2) = hWnd                               ' HELPINFO_WINDOW
        Win32.GetCursorPos VarPtr(h(4))
        SendTo w, 83, 0, VarPtr(h(0))
    Case 269, 270, 271: PlainComposition w, Msg, B                        ' WM_IME_...COMPOSITION
    Case 581, 582, 583: If TouchProc <> 0 Then CallProc TouchProc, hWnd, Msg, A, B         ' WM_POINTER...: it becomes the mouse
    Case 83, 123, 281, 282, 522, 526, 793
        ' and WM_CONTEXTMENU, WM_GESTURE, WM_GESTURENOTIFY, WM_MOUSEWHEEL, WM_MOUSEHWHEEL, WM_APPCOMMAND
        If Not w.IsTop Then
            PlainProc = SendTo(WinOf(w.Parent), Msg, A, B)
        ElseIf w.Host <> 0 Then
            PlainProc = Win32.SendMessageW(w.Host, Msg, A, B)
        End If
    Case 260, 261, 262                                                    ' WM_SYSKEYDOWN, WM_SYSKEYUP, WM_SYSCHAR
        SystemKey w, Msg, A, B
    Case 256: If A = 121 Then SystemKey w, 260, A, B
    Case 274: SystemCommand w, A, B                                       ' WM_SYSCOMMAND
    Case 24                                                               ' WM_SHOWWINDOW
    Case 36                                                               ' WM_GETMINMAXINFO
    Case 127: PlainProc = IIf(A = 1, w.IconBig, w.IconSmall)              ' WM_GETICON
    Case 128                                                              ' WM_SETICON
        If A = 1 Then PlainProc = w.IconBig: w.IconBig = B Else PlainProc = w.IconSmall: w.IconSmall = B
        If w.IsTop Then
            If w.AtMapped Then XIcon w
        ElseIf (w.Style And &HC00000) = &HC00000 Then
            FrameAgain w
        End If
    Case 306 To 312                                                       ' WM_CTLCOLOR...
        If Msg = 311 Then
            Win32.SetTextColor A, Win32.GetSysColor(18)
            Win32.SetBkColor A, Win32.GetSysColor(20)
            PlainProc = Win32.GetSysColorBrush(24)
            If Win32.GetSysColor(15) <> Win32.GetSysColor(20) Then PlainProc = Gdi.ScrollBrush()
        Else
            i = IIf(Msg = 306 Or Msg = 307 Or Msg = 308, 5, 15)
            Win32.SetTextColor A, Win32.GetSysColor(8)
            Win32.SetBkColor A, Win32.GetSysColor(i)
            PlainProc = Win32.GetSysColorBrush(i)
        End If
    Case 791                                                              ' WM_PRINT
        If (B And 8) <> 0 Then SendTo w, 20, A, 0
        If (B And 4) <> 0 Then SendTo w, 792, A, B
    End Select
End Function

Private Sub PutRect(R() As Long, ByVal w As WinData)
    R(0) = 0: R(1) = 0: R(2) = w.ClientW: R(3) = w.ClientH
End Sub

' A class's brush: a real one, or the number of a system color and 1.
Private Function BrushOf(ByVal Brush As LongLong) As LongLong
    If Brush > 0 And Brush < 32 Then BrushOf = Win32.GetSysColorBrush(Brush - 1) Else BrushOf = Brush
End Function

' The smallest and largest size that a window may have.
Private Sub Changing(ByVal w As WinData, ByVal P As LongLong)
    Dim m(0 To 4) As LongLong, q As LongLong, f As Long, x As Long
    f = MemLong(P + 32)
    If (f And 1) <> 0 Or (w.Style And &H20000000) <> 0 Then Exit Sub
    If (w.Style And &H40000) = 0 And (w.Style And &HC0C00000) <> &HC00000 Then Exit Sub
    BigPlace w, m
    q = VarPtr(m(0))
    If MemLong(P + 24) > MemLong(q + 32) Then MemLong(P + 24) = MemLong(q + 32)
    If MemLong(P + 28) > MemLong(q + 36) Then MemLong(P + 28) = MemLong(q + 36)
    If (w.Style And &H1000000) = 0 Then
        If MemLong(P + 24) < MemLong(q + 24) Then MemLong(P + 24) = MemLong(q + 24)
        If MemLong(P + 28) < MemLong(q + 28) Then MemLong(P + 28) = MemLong(q + 28)
    End If
End Sub

' ---------------------------------------------------------------- outside the client area

Public Sub FrameAgain(ByVal w As WinData)
    If IsSeen(w) Then w.DirtyFrame = True: PaintsWait = True
End Sub

Private Sub DrawFrame(ByVal w As WinData)
    Dim dc As LongLong, i As Long
    dc = OpenDc(w, PART_FRAME)
    If HasCaption(w) Then
        CallProc CaptionProc, w.Handle, CAPTION_PAINT, dc, 0
    Else
        If HasBar(w) Then
            i = Win32.SaveDC(dc)
            Win32.SetViewportOrgEx dc, w.OutLeft, w.OutTop, 0
            CallProc BarProc, w.Handle, BAR_PAINT, dc, 0
            Win32.RestoreDC dc, i
        End If
        If Not (w.Managed And HasManagerFrame(w.Style)) Then Frames.FramePaint w.Handle, dc
    End If
    CloseDc dc
End Sub

' X, Y: on the screen.
Private Function HitTest(ByVal w As WinData, ByVal X As Long, ByVal Y As Long) As Long
    Dim cx As Long, cy As Long
    ClientPlace w, cx, cy
    X = X - cx: Y = Y - cy
    If X >= 0 And Y >= 0 And X < w.ClientW And Y < w.ClientH Then HitTest = 1: Exit Function
    If Y < 0 And Y >= w.OutTop - w.InTop And X >= 0 And X < w.ClientW Then If HasBar(w) Then HitTest = 5: Exit Function      ' HTMENU
    X = X + w.InLeft: Y = Y + w.InTop
    If HasCaption(w) Then HitTest = CallProc(CaptionProc, w.Handle, CAPTION_HIT, X, Y) Else HitTest = Frames.FrameHit(w.Handle, X, Y)
End Function

Private Sub FrameMouse(ByVal w As WinData, ByVal Msg As Long, ByVal Hit As LongLong, ByVal L As LongLong)
    Dim x As Long, y As Long, m(0 To 3) As LongLong
    If Hit = 5 Or Hit = 8 Or Hit = 9 Or Hit = 20 Or Hit = 3 Then
        If HasBar(w) Then
            ClientPlace w, x, y
            x = PlaceIn(L, 0) - x: y = PlaceIn(L, 16) - y + w.InTop - w.OutTop
            If BarMessage(w, BAR_MOUSE, Msg + 352, 0, (x And &HFFFFFFFF^) Or CLngLng(y) * 4294967296^) Then Exit Sub
        End If
    End If
    If w.Handle = 0 Then Exit Sub
    If HasCaption(w) Then
        m(0) = w.Handle: m(1) = Msg: m(2) = Hit: m(3) = L
        If CallProc(CaptionProc, w.Handle, CAPTION_MOUSE, VarPtr(m(0)), 0) <> 0 Then Exit Sub
    End If
    Frames.FrameMouse w.Handle, Msg, Hit, L
End Sub

Private Function ShowPointer(ByVal w As WinData, ByVal B As LongLong) As LongLong
    Select Case PlaceIn(B, 0)
    Case 1
        If w.Kind.Pointer = 0 Then Exit Function
        Win32.SetCursor w.Kind.Pointer
    Case 10, 11: Win32.SetCursor Win32.LoadCursorW(0, 32644)
    Case 12, 15: Win32.SetCursor Win32.LoadCursorW(0, 32645)
    Case 13, 17: Win32.SetCursor Win32.LoadCursorW(0, 32642)
    Case 14, 16: Win32.SetCursor Win32.LoadCursorW(0, 32643)
    Case -2
        If PlaceIn(B, 16) > 512 Then Win32.MessageBeep 0
        Win32.SetCursor Win32.LoadCursorW(0, 32512)
    Case Else: Win32.SetCursor Win32.LoadCursorW(0, 32512)
    End Select
    ShowPointer = 1
End Function

' ---------------------------------------------------------------- Alt, F10, and the commands of the system menu

Private Sub SystemKey(ByVal w As WinData, ByVal Msg As Long, ByVal A As LongLong, ByVal B As LongLong)
    Dim t As WinData
    Set t = TopOf(w)
    If Msg = 260 And A = 121 And Win32.GetKeyState(16) < 0 Then           ' Shift+F10
        SendTo w, 123, w.Handle, -1
        Exit Sub
    End If
    If t.Host <> 0 Then Win32.SendMessageW t.Host, Msg, A, B: Exit Sub
    If Msg = 260 And A = 115 And (B And &H20000000) <> 0 Then             ' Alt+F4
        If (t.Style And &H8080000) = &H80000 Then Win32.PostMessageW t.Handle, 274, &HF060&, 0
        Exit Sub
    End If
    If HasBar(t) Then BarMessage t, BAR_KEY, Msg, A, B
End Sub

Private Sub SystemCommand(ByVal w As WinData, ByVal A As LongLong, ByVal B As LongLong)
    If HasCaption(w) Then If CallProc(CaptionProc, w.Handle, CAPTION_COMMAND, A, B) <> 0 Then Exit Sub
    Select Case A And &HFFF0&
    Case &HF060&: SendTo w, 16, 0, 0                                      ' SC_CLOSE
    Case &HF020&: ShowAs w, 6                                             ' SC_MINIMIZE
    Case &HF030&: ShowAs w, 3                                             ' SC_MAXIMIZE
    Case &HF120&: ShowAs w, 9                                             ' SC_RESTORE
    Case &HF180&: HelpMode w                                              ' SC_CONTEXTHELP
    Case &HF100&: If HasBar(w) Then BarMessage w, BAR_KEY, 274, A, B      ' SC_KEYMENU
    End Select
End Sub

' The mouse has a "?": the window that is clicked gets WM_HELP. Esc and the other buttons end it.
Private Sub HelpMode(ByVal w As WinData)
    Dim m(0 To 5) As LongLong, n As Long, h As LongLong, p As LongLong, i(0 To 4) As LongLong, hWnd As LongLong, clicked As Boolean
    hWnd = w.Handle
    Win32.SetCapture hWnd
    Win32.SetCursor Win32.LoadCursorW(0, 32651)                           ' IDC_HELP
    Do While Win32.GetCapture() = hWnd
        If Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 1) = 0 Then
            Win32.WaitMessage
        Else
            n = m(1) And &HFFFFFFFF^
            Select Case n
            Case 18: Win32.PostMessageW hWnd, 18, m(2), 0: Exit Do        ' WM_QUIT is for the program's own loop
            Case 513, 515: Win32.GetCursorPos VarPtr(p): clicked = True: Exit Do
            Case 514
            Case 516 To 521: Exit Do
            Case 256, 260: If m(2) = 27 Then Exit Do
            Case 512, 257, 258, 261, 262, 77
            Case Else: Win32.DispatchMessageW VarPtr(m(0))
            End Select
        End If
    Loop
    If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
    Win32.SetCursor Win32.LoadCursorW(0, 32512)
    If Not clicked Then Exit Sub
    h = Win32.WindowFromPoint(p)
    If h = 0 Then Exit Sub
    i(0) = 40 + 4294967296^: i(2) = h: i(4) = p                           ' HELPINFO, HELPINFO_WINDOW
    Win32.SendMessageW h, 83, 0, VarPtr(i(0))
End Sub
