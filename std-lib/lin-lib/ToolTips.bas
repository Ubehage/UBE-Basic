Attribute VB_Name = "ToolTips"
' The window that shows a tool tip, "tooltips_class32" of Windows' common controls: one tool (all of a window), whose mouse messages are told to it.
' It appears when the mouse rests, and goes after some seconds, with a button, or when the mouse leaves the tool.
Option Explicit

Private Const TIP_NONE As Long = 0
Private Const TIP_WAITS As Long = 1            ' for the mouse to rest
Private Const TIP_SHOWN As Long = 2
Private Const TIP_DONE As Long = 3             ' was shown; not again for this tool
Private Const TIMER_REST As Long = 1
Private Const TIMER_AWAY As Long = 2           ' looks whether the mouse has left
Private Const TIMER_END As Long = 3
Private Const LINES As Long = &HA50            ' DT_NOPREFIX, DT_EXTERNALLEADING, DT_EXPANDTABS, DT_WORDBREAK

Private Function DataOf(ByVal hWnd As LongPtr) As TipData
    Dim d As TipData, at As LongLong
    at = Win32.GetWindowLongPtrW(hWnd, 0)
    If at = 0 Then Exit Function
    MemLongLong(VarPtr(d)) = at
    Set DataOf = d
    MemLongLong(VarPtr(d)) = 0                 ' (the window holds it)
End Function

Private Sub Create(ByVal hWnd As LongPtr)
    Dim d As TipData, m(0 To 125) As Long
    Set d = New TipData
    d.Wide = 32767
    m(0) = 504                                 ' NONCLIENTMETRICSW
    Win32.SystemParametersInfoW 41, 504, VarPtr(m(0)), 0                             ' SPI_GETNONCLIENTMETRICS
    d.Font = Win32.CreateFontW(m(79), 0, 0, 0, m(83), 0, 0, 0, 1, 0, 0, 0, 0, VarPtr(m(86))) ' lfStatusFont: height, weight, DEFAULT_CHARSET, name
    Win32.SetWindowLongPtrW hWnd, 0, ObjPtr(d)
    MemLongLong(VarPtr(d)) = 0                 ' (the window holds it)
End Sub

Public Function TipProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim d As TipData, gone As TipData, paint(0 To 8) As LongLong
    Set d = DataOf(hWnd)
    If d Is Nothing Then
        If Msg = 129 Then Create hWnd          ' WM_NCCREATE
        TipProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Exit Function
    End If
    Select Case Msg
    Case 15                                    ' WM_PAINT
        Draw hWnd, d, Win32.BeginPaint(hWnd, VarPtr(paint(0)))
        Win32.EndPaint hWnd, VarPtr(paint(0))
    Case 792: Draw hWnd, d, W                  ' WM_PRINTCLIENT
    Case 20: TipProc = 1                       ' WM_ERASEBKGND
    Case 132: TipProc = -1                     ' WM_NCHITTEST: HTTRANSPARENT
    Case 33: TipProc = 3                       ' WM_MOUSEACTIVATE: MA_NOACTIVATE
    Case 49: TipProc = d.Font                  ' WM_GETFONT
    Case 275: Tick hWnd, d, W                  ' WM_TIMER
    Case 1031: Relay hWnd, d, MemLong(L + 8)   ' TTM_RELAYEVENT, with a MSG
    Case 1048                                  ' TTM_SETMAXTIPWIDTH
        TipProc = d.Wide
        d.Wide = L
    Case 1074                                  ' TTM_ADDTOOLW, with a TOOLINFOW
        d.Tool = MemLongLong(L + 8)
        d.Text = TextAt(MemLongLong(L + 48))
        TipProc = 1
    Case 1075                                  ' TTM_DELTOOLW
        Leave hWnd, d, TIP_NONE
        d.Tool = 0: d.Text = ""
    Case Else
        TipProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        If Msg = 130 Then                      ' WM_NCDESTROY
            Win32.SetWindowLongPtrW hWnd, 0, 0
            Win32.DeleteObject d.Font
            MemLongLong(VarPtr(gone)) = ObjPtr(d)                                    ' (let go at the end of this procedure)
        End If
    End Select
End Function

Private Function TextAt(ByVal P As LongPtr) As String
    Dim n As LongLong
    If P = 0 Then Exit Function
    Do While MemInteger(P + n * 2) <> 0: n = n + 1: Loop
    TextAt = Space$(n)
    MemCopy StrPtr(TextAt), P, n * 2
End Function

' ---------------------------------------------------------------- when it is seen

' A mouse message of the tool.
Private Sub Relay(ByVal hWnd As LongPtr, ByVal D As TipData, ByVal Msg As Long)
    Dim p As LongLong
    Select Case Msg
    Case 512, 160                              ' WM_MOUSEMOVE, WM_NCMOUSEMOVE
        If D.State = TIP_SHOWN Then
            Win32.GetCursorPos VarPtr(p)
            If p <> D.At Then D.At = p: Win32.SetTimer hWnd, TIMER_END, 5000, 0      ' (not for the message that the tip itself causes by coming up)
        ElseIf D.State <> TIP_DONE And D.Text <> "" Then
            D.State = TIP_WAITS
            Win32.SetTimer hWnd, TIMER_REST, 500, 0
        End If
    Case 513, 516, 519, 161, 164, 167          ' a button goes down
        Leave hWnd, D, TIP_DONE
    End Select
End Sub

' The tool may be on an ActiveX control without a window: it is never shown, but lies where the control is seen.
Private Function IsOver(ByVal Tool As LongPtr, ByVal X As Long, ByVal Y As Long) As Boolean
    Dim r(0 To 3) As Long
    r(0) = X: r(1) = Y
    IsOver = (Win32.WindowFromPoint(MemLongLong(VarPtr(r(0)))) = Tool)
    If IsOver Or Win32.IsWindowVisible(Tool) <> 0 Or Win32.GetWindowRect(Tool, VarPtr(r(0))) = 0 Then Exit Function
    IsOver = (X >= r(0) And X < r(2) And Y >= r(1) And Y < r(3))
End Function

Private Sub Tick(ByVal hWnd As LongPtr, ByVal D As TipData, ByVal Timer As LongPtr)
    Dim p(0 To 1) As Long, there As Boolean
    Win32.GetCursorPos VarPtr(p(0))
    there = IsOver(D.Tool, p(0), p(1))
    If Timer = TIMER_REST Then Win32.KillTimer hWnd, TIMER_REST
    If Not there Then
        Leave hWnd, D, TIP_NONE
    ElseIf Timer = TIMER_END Then
        Leave hWnd, D, TIP_DONE
    ElseIf Timer = TIMER_REST And D.State = TIP_WAITS Then
        Appear hWnd, D, p(0), p(1)
    End If
End Sub

Private Sub Leave(ByVal hWnd As LongPtr, ByVal D As TipData, ByVal State As Long)
    Dim i As Long
    If D.State = TIP_SHOWN Then Win32.ShowWindow hWnd, 0
    For i = TIMER_REST To TIMER_END: Win32.KillTimer hWnd, i: Next
    D.State = State
End Sub

' Under the mouse at X, Y, or above it where the screen ends.
Private Sub Appear(ByVal hWnd As LongPtr, ByVal D As TipData, ByVal X As Long, ByVal Y As Long)
    Dim r(0 To 3) As Long, s(0 To 9) As Long, dc As LongPtr, font As LongPtr, wide As Long, high As Long, below As Long, at(0 To 1) As Long
    dc = Win32.GetDC(hWnd)
    font = Win32.SelectObject(dc, D.Font)
    r(2) = D.Wide
    Win32.DrawTextW dc, StrPtr(D.Text), Len(D.Text), VarPtr(r(0)), LINES Or 1024  ' DT_CALCRECT
    Win32.SelectObject dc, font
    Win32.ReleaseDC hWnd, dc
    wide = r(2) + 6: high = r(3) + 4
    s(0) = 40                                  ' MONITORINFO: the screen at 1 to 4
    at(0) = X: at(1) = Y
    D.At = MemLongLong(VarPtr(at(0)))
    Win32.GetMonitorInfoW Win32.MonitorFromPoint(MemLongLong(VarPtr(at(0))), 2), VarPtr(s(0))                          ' MONITOR_DEFAULTTONEAREST
    If X + wide >= s(3) Then X = s(3) - 1 - wide
    If X < s(1) Then X = s(1)
    below = Win32.GetSystemMetrics(14) * 9 \ 16                                      ' SM_CYCURSOR: where the arrow ends
    If Y + below + high >= s(4) Then Y = Y - high Else Y = Y + below
    D.State = TIP_SHOWN
    Win32.SetWindowPos hWnd, -1, X, Y, wide, high, &H50                              ' HWND_TOPMOST; SWP_NOACTIVATE, SWP_SHOWWINDOW
    Win32.InvalidateRect hWnd, 0, 1
    Win32.SetTimer hWnd, TIMER_AWAY, 100, 0
    Win32.SetTimer hWnd, TIMER_END, 5000, 0
End Sub

' ---------------------------------------------------------------- its picture

Private Sub Draw(ByVal hWnd As LongPtr, ByVal D As TipData, ByVal Dc As LongPtr)
    Dim r(0 To 3) As Long, font As LongPtr
    Win32.GetClientRect hWnd, VarPtr(r(0))
    GlyphFrame Dc, r, 6, 6                     ' COLOR_WINDOWFRAME
    GlyphFill Dc, r(0), r(1), r(2), r(3), 24   ' COLOR_INFOBK
    r(0) = r(0) + 2: r(1) = r(1) + 1
    font = Win32.SelectObject(Dc, D.Font)
    Win32.SetTextColor Dc, Win32.GetSysColor(23)                                     ' COLOR_INFOTEXT
    Win32.SetBkMode Dc, 1                      ' TRANSPARENT
    Win32.DrawTextW Dc, StrPtr(D.Text), Len(D.Text), VarPtr(r(0)), LINES
    Win32.SelectObject Dc, font
End Sub
