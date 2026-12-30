Attribute VB_Name = "Captions"
' The frames of windows that stand in another one and have a caption, as MDI children do: Windows' look for them (light blue, with wide buttons),
' and what the mouse and the keys do with them.
Option Explicit

Private Const BUTTON_WIDE As Long = 32
Private Const BUTTON_HIGH As Long = 18

' The colors of a button: its edge, the light line in that, the upper half from top to bottom, the lower half. (RRGGBB)
Private Const PLAIN As String = "5D6F88DFE8F2C3D4E7BED3E898B1CCB7D0E9"
Private Const HELD As String = "515E6CACBEC97F9AAC5D778C203B5227C9C8"
Private Const DEAD As String = "8299B4C3D4E7B5CAE1B5CDE4A3BCD7B7D0E9"
Private Const DEAD_FADED As String = "96A0ABD3DEE9C4D2E0CAD7E5CCDAE9D5E3F2"
Private Const FADED As String = "838EA8D1DBE5BDCBDAC3D0E0C5D3E3CEDCEB"
Private Const RED As String = "431422F0CCC5E9A99CDF9587B8432CD27E6F"
Private Const RED_HELD As String = "431422D2BCB2BB917CB1796B7B1600B18543"

Private PerThread mX As Long              ' where the button went down, on the screen
Private PerThread mY As Long

' ---------------------------------------------------------------- measures

' R: left, top, right, bottom, of the frame alone.
Public Sub CaptionInsets(ByVal hWnd As LongPtr, ByVal Style As LongLong, ByVal ExStyle As LongLong, R() As Long)
    Dim i As Long, e As Long
    e = FrameWide()
    If (ExStyle And 512) <> 0 Then e = e + Win32.GetSystemMetrics(45)      ' WS_EX_CLIENTEDGE, SM_CXEDGE
    For i = 0 To 3: R(i) = e: Next
    R(1) = e + Win32.GetSystemMetrics(4)                              ' SM_CYCAPTION
End Sub

Private Function FrameWide() As Long
    FrameWide = Win32.GetSystemMetrics(32) + Win32.GetSystemMetrics(92)      ' SM_CXSIZEFRAME, SM_CXPADDEDBORDER
End Function

Private Function StyleOf(ByVal hWnd As LongLong) As LongLong
    StyleOf = Win32.GetWindowLongPtrW(hWnd, -16)
End Function

Private Function IsTool(ByVal hWnd As LongLong) As Boolean
    IsTool = (Win32.GetWindowLongPtrW(hWnd, -20) And 128) <> 0        ' WS_EX_TOOLWINDOW
End Function

' The place of a button in the window: 20 (HTCLOSE), 9 (HTMAXBUTTON), 8 (HTMINBUTTON), 3 (HTSYSMENU: the icon). False: it has none.
Private Function ButtonAt(ByVal hWnd As LongLong, ByVal Which As Long, B() As Long) As Boolean
    Dim r(0 To 3) As Long, s As LongLong, edge As Long, i As Long
    s = StyleOf(hWnd)
    If (s And &H80000) = 0 Then Exit Function                         ' WS_SYSMENU
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    edge = IIf((s And &H20000000) <> 0, 5, FrameWide() + 2)
    B(1) = edge: B(3) = edge + BUTTON_HIGH
    If IsTool(hWnd) Then
        If Which <> 20 Then Exit Function
        B(1) = edge + 1: B(3) = B(1) + 16
        B(2) = r(2) - r(0) - edge: B(0) = B(2) - 16
        ButtonAt = True
        Exit Function
    End If
    If Which = 3 Then
        If IconOf(hWnd) = 0 Then Exit Function
        B(0) = edge: B(1) = edge + 1: B(2) = B(0) + 16: B(3) = B(1) + 16
        ButtonAt = True
        Exit Function
    End If
    If Which <> 20 And (s And &H30000) = 0 Then Exit Function
    If Which = 9 Then i = 1
    If Which = 8 Then i = 2
    B(2) = r(2) - r(0) - edge - i * (BUTTON_WIDE + 2): B(0) = B(2) - BUTTON_WIDE
    ButtonAt = True
End Function

Private Function IsDead(ByVal hWnd As LongLong, ByVal Which As Long) As Boolean
    If Which = 8 Then IsDead = (StyleOf(hWnd) And &H20000) = 0
    If Which = 9 Then IsDead = (StyleOf(hWnd) And &H10000) = 0
End Function

' The small icon of a window, 0 for none.
Public Function IconOf(ByVal hWnd As LongPtr) As LongPtr
    If (StyleOf(hWnd) And &H80000) = 0 Or (Win32.GetWindowLongPtrW(hWnd, -20) And 129) <> 0 Then Exit Function      ' (none in dialogs)
    IconOf = Win32.SendMessageW(hWnd, 127, 0, 0)                      ' WM_GETICON: ICON_SMALL, ICON_BIG
    If IconOf = 0 Then IconOf = Win32.SendMessageW(hWnd, 127, 1, 0)
    If IconOf = 0 Then IconOf = Win32.LoadIconW(0, 32512)
End Function

' What is at a place of the window: HTCAPTION, HTSYSMENU ...; the borders of one that can be sized say in which way.
Public Function CaptionHit(ByVal hWnd As LongPtr, ByVal X As Long, ByVal Y As Long) As Long
    Dim r(0 To 3) As Long, i(0 To 3) As Long, w As Long, h As Long, s As LongLong, k As Long, c As Long
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    w = r(2) - r(0): h = r(3) - r(1)
    If X < 0 Or Y < 0 Or X >= w Or Y >= h Then Exit Function          ' HTNOWHERE
    s = StyleOf(hWnd)
    CaptionInsets hWnd, s, 0, i
    If (s And &H20000000) <> 0 Then i(0) = 3: i(1) = h: i(2) = 3: i(3) = 3
    If X >= i(0) And X < w - i(2) And Y >= i(3) And Y < i(1) - 1 Then CaptionHit = ButtonUnder(hWnd, X - i(0), w - i(2) - X)
    If CaptionHit <> 0 Then Exit Function
    If X >= i(0) And Y >= i(1) And X < w - i(2) And Y < h - i(3) Then CaptionHit = 1: Exit Function
    If (s And &H20040000) <> &H40000 Then                             ' it cannot be sized: HTCAPTION, HTBORDER
        CaptionHit = IIf(Y < i(1), 2, 18)
        Exit Function
    End If
    If Y <= i(3) Then k = 3 Else If Y >= h - i(3) Then k = 6
    c = Choose(k \ 3 + 1, 0, 11, 10)                                 ' (the corners are wider than the borders)
    If X < i(0) + c Then k = k + 1 Else If X >= w - i(2) - IIf(c > 0, c - 1, 0) Then k = k + 2
    CaptionHit = IIf(k = 0, 2, 9 + k)                                 ' HTCAPTION, HTLEFT ...
End Function

' FromLeft, FromRight: how far a place is from the borders. The buttons are a bit larger for the mouse than they look.
Private Function ButtonUnder(ByVal hWnd As LongLong, ByVal FromLeft As Long, ByVal FromRight As Long) As Long
    Dim b(0 To 3) As Long
    If FromRight > 0 And FromRight <= 35 Then
        If FromRight <= 21 Or Not IsTool(hWnd) Then If ButtonAt(hWnd, 20, b) Then ButtonUnder = 20
    ElseIf FromRight > 35 And FromRight <= 68 Then
        If ButtonAt(hWnd, 9, b) Then ButtonUnder = 9
    ElseIf FromRight > 70 And FromRight <= 103 Then
        If ButtonAt(hWnd, 8, b) Then ButtonUnder = 8
    End If
    If ButtonUnder = 0 And FromLeft < 19 Then If ButtonAt(hWnd, 3, b) Then ButtonUnder = 3
End Function

' ---------------------------------------------------------------- the look

Public Sub CaptionPaint(ByVal hWnd As LongPtr, ByVal Dc As LongPtr)
    Dim r(0 To 3) As Long, i(0 To 3) As Long, w As Long, h As Long, lit As Boolean, k As MdiKid, foot As Long
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    w = r(2) - r(0): h = r(3) - r(1)
    Set k = MdiClient.KidAt(hWnd)
    If Not k Is Nothing Then lit = k.IsLit
    CaptionInsets hWnd, 0, 0, i
    foot = IIf(lit, &HB9D1EA, &HD7E4F2)
    If (StyleOf(hWnd) And &H20000000) <> 0 Then i(1) = h
    Shade Dc, 0, 0, w, i(1), IIf(lit, &H98B4D0, &HBFCDDB), foot
    Fill Dc, 0, i(1), i(0), h - i(1), foot
    Fill Dc, w - i(2), i(1), i(2), h - i(1), foot
    Fill Dc, i(0), h - i(3), w - i(0) - i(2), i(3), foot
    Edge Dc, 0, 0, w, h, IIf(lit, &H343434, &H4D4D4D), IIf(lit, &H343434, &H4D4D4D)
    Edge Dc, 1, 1, w - 2, h - 2, IIf(lit, &HFFFFFF, &HE9ECF3), IIf(lit, &H44CFF2, &HE9ECF3)
    PaintButtons hWnd, Dc, k, lit
    PaintTitle hWnd, Dc, i(0), i(1), w, lit
End Sub

Private Sub PaintButtons(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal K As MdiKid, ByVal Lit As Boolean)
    Dim which As Variant, b(0 To 3) As Long, down As Boolean, c As String, s As LongLong, r As Long, sign As Long
    s = StyleOf(hWnd)
    For Each which In Array(20, 9, 8)
        If ButtonAt(hWnd, which, b) Then
            down = False
            If Not K Is Nothing Then down = (K.Pressed = which)
            c = IIf(Lit, PLAIN, FADED)
            If which = 20 And Lit Then c = RED
            If IsDead(hWnd, which) Then c = IIf(Lit, DEAD, DEAD_FADED)
            If down Then c = IIf(which = 20, RED_HELD, HELD)
            sign = which
            If (which = 9 And (s And &H1000000) <> 0) Or (which = 8 And (s And &H20000000) <> 0) Then sign = 0      ' (it restores)
            If IsTool(hWnd) Then
                Fill Dc, b(0) + 1, b(1) + 1, 14, 14, IIf(down, &H993D3D, IIf(Lit, &HC75050, &HBFBFBF))
                Cross Dc, b(0) + 5, b(1) + 5, 5, 1, &HFFFFFF
            Else
                PaintButton Dc, b, c, sign, IIf(IsDead(hWnd, which) And Lit, &H79879B, &H535666)
            End If
        End If
    Next
    If ButtonAt(hWnd, 3, b) Then r = Win32.DrawIconEx(Dc, b(0), b(1), IconOf(hWnd), 16, 16, 0, 0, 3)
End Sub

Private Sub PaintButton(ByVal Dc As LongLong, B() As Long, ByVal Colors As String, ByVal Sign As Long, ByVal Ink As Long)
    Dim w As Long, half As Long, x As Long, y As Long, c(0 To 5) As Long, i As Long
    For i = 0 To 5: c(i) = Val("&H" & Mid$(Colors, i * 6 + 1, 6) & "&"): Next
    w = B(2) - B(0)
    half = (B(3) - B(1)) \ 2
    Shade Dc, B(0), B(1), w, half - 1, c(2), c(3)
    Shade Dc, B(0), B(1) + half - 1, w, half + 1, c(4), c(5)
    Edge Dc, B(0) + 1, B(1) + 1, w - 2, 2 * half - 2, c(1), c(1)
    Fill Dc, B(0) + 1, B(1), w - 2, 1, c(0)
    Fill Dc, B(0) + 1, B(3) - 1, w - 2, 1, c(0)
    Fill Dc, B(0), B(1) + 1, 1, 2 * half - 2, c(0)
    Fill Dc, B(2) - 1, B(1) + 1, 1, 2 * half - 2, c(0)
    x = B(0) + (w - 11) \ 2: y = B(1) + half - 5
    Select Case Sign
    Case 20                                                           ' a cross with an edge
        For i = 1 To 3: Cross Dc, x + 2, y + i, 7, 5, Ink: Next
        Cross Dc, x + 2, y + 2, 7, 3, &HFFFFFF
    Case 9: Box Dc, x, y, 11, 9, 2, Ink
    Case 8: Fill Dc, x, y + 4, 11, 5, Ink: Fill Dc, x + 1, y + 5, 9, 3, &HFFFFFF
    Case Else
        Box Dc, x + 3, y - 1, 8, 8, 2, Ink
        Box Dc, x - 1, y + 2, 8, 8, 1, Ink
    End Select
End Sub

' A window as a sign: a white band, Band pixels wide, between two dark lines.
Private Sub Box(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Band As Long, ByVal Ink As Long)
    Fill Dc, X, Y, Wide, High, Ink
    Fill Dc, X + 1, Y + 1, Wide - 2, High - 2, &HFFFFFF
    Fill Dc, X + 1 + Band, Y + 2 + Band \ 2, Wide - 2 - 2 * Band, High - 4 - 2 * (Band \ 2), Ink
    Fill Dc, X + 2 + Band, Y + High \ 2, Wide - 4 - 2 * Band, 1, &HC5D3E3
End Sub

' Two strokes from corner to corner, each line Thick pixels wide.
Private Sub Cross(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Size As Long, ByVal Thick As Long, ByVal Ink As Long)
    Dim i As Long
    For i = 0 To Size - 1
        Fill Dc, X + i - Thick \ 2, Y + i, Thick, 1, Ink
        Fill Dc, X + Size - 1 - i - Thick \ 2, Y + i, Thick, 1, Ink
    Next
End Sub

Private Sub PaintTitle(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal Edge As Long, ByVal High As Long, ByVal Wide As Long, ByVal Lit As Boolean)
    Dim r(0 To 3) As Long, b(0 To 3) As Long, s As String, k As Long, font As LongLong, old As LongLong, which As Variant
    font = MenuBars.SystemFont(IIf(IsTool(hWnd), 31, 6), False, False)       ' lfSmCaptionFont, lfCaptionFont
    r(0) = Edge + 2: r(2) = Wide - Edge
    If ButtonAt(hWnd, 3, b) Then r(0) = b(2) + 4
    For Each which In Array(20, 9, 8)
        If ButtonAt(hWnd, which, b) Then r(2) = b(0) - 2
    Next
    r(1) = IIf((StyleOf(hWnd) And &H20000000) <> 0, 3, Edge): r(3) = High
    k = Win32.GetWindowTextLengthW(hWnd)
    s = Space$(k + 1)
    k = Win32.GetWindowTextW(hWnd, StrPtr(s), k + 1)
    If k = 0 Or r(2) <= r(0) Then Win32.DeleteObject font: Exit Sub
    old = Win32.SelectObject(Dc, font)
    Win32.SetBkMode Dc, 1
    Win32.SetTextColor Dc, IIf(Lit, 0, &H999999)
    k = Win32.DrawTextW(Dc, StrPtr(s), k, VarPtr(r(0)), &H8824)       ' DT_VCENTER, SINGLELINE, NOPREFIX, END_ELLIPSIS
    Win32.SelectObject Dc, old
    Win32.DeleteObject font
End Sub

Private Sub Fill(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Color As Long)
    Dim r(0 To 3) As Long, b As LongLong
    r(0) = X: r(1) = Y: r(2) = X + Wide: r(3) = Y + High
    b = Win32.CreateSolidBrush((Color And 255) * 65536 Or (Color And &HFF00&) Or Color \ 65536)
    Win32.FillRect Dc, VarPtr(r(0)), b
    Win32.DeleteObject b
End Sub

' Line for line from one color to another.
Private Sub Shade(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, _
        ByVal First As Long, ByVal Last As Long)
    Dim i As Long, k As Long, c As Long, a As Long
    For i = 0 To High - 1
        c = 0
        For k = 0 To 2
            a = (First \ 256 ^ k) And 255
            c = c + CLng(a + (((Last \ 256 ^ k) And 255) - a) * i / IIf(High > 1, High - 1, 1)) * 256 ^ k
        Next
        Fill Dc, X, Y + i, Wide, 1, c
    Next
End Sub

' A line around: left and top, right and bottom.
Private Sub Edge(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal C1 As Long, ByVal C2 As Long)
    Fill Dc, X, Y + High - 1, Wide, 1, C2
    Fill Dc, X + Wide - 1, Y, 1, High, C2
    Fill Dc, X, Y, Wide - 1, 1, C1
    Fill Dc, X, Y, 1, High - 1, C1
End Sub

Private Sub PaintAgain(ByVal hWnd As LongLong)
    Dim dc As LongLong
    If Win32.IsWindowVisible(hWnd) = 0 Then Exit Sub
    dc = Win32.GetWindowDC(hWnd)
    CaptionPaint hWnd, dc
    Win32.ReleaseDC hWnd, dc
End Sub

' ---------------------------------------------------------------- the mouse

' A message of the mouse on the frame: W what is there (CaptionHit), L the place on the screen. True when it was used.
Public Function CaptionMouse(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Boolean
    Dim s As LongLong, code As Long
    s = StyleOf(hWnd)
    mX = PlaceOf(L, 1): mY = PlaceOf(L, 65536)
    CaptionMouse = True
    Select Case Msg
    Case 161                                                          ' WM_NCLBUTTONDOWN
        MdiClient.ActivateKid hWnd
        Select Case W
        Case 2: code = &HF012&                                        ' SC_MOVE with the mouse
        Case 10 To 17: code = &HF000& + W - 9                         ' SC_SIZE
        Case 3: code = &HF093&                                        ' SC_MOUSEMENU
        Case 8, 9, 20
            If Not IsDead(hWnd, W) Then If HoldButton(hWnd, W) Then code = CodeOf(s, W)
        End Select
    Case 163                                                          ' WM_NCLBUTTONDBLCLK
        If W = 3 Then code = &HF060&
        If W = 2 Then
            If (s And &H21000000) <> 0 Then code = &HF120& Else If (s And &H10000) <> 0 Then code = &HF030&
        ElseIf W = 8 Or W = 9 Or W = 20 Then
            CaptionMouse = CaptionMouse(hWnd, 161, W, L)
            Exit Function
        End If
    Case 164: MdiClient.ActivateKid hWnd                              ' WM_NCRBUTTONDOWN
    Case 165                                                          ' WM_NCRBUTTONUP
        If (W = 2 Or W = 3) And (s And &H80000) <> 0 Then ShowMenu hWnd, mX, mY, 2
    Case Else: CaptionMouse = False
    End Select
    If code <> 0 Then Win32.SendMessageW hWnd, 274, code, L           ' WM_SYSCOMMAND
End Function

Private Function PlaceOf(ByVal L As LongLong, ByVal Part As Long) As Long
    PlaceOf = (L \ Part) And 65535
    If PlaceOf > 32767 Then PlaceOf = PlaceOf - 65536
End Function

' What a button does: SC_CLOSE, SC_MAXIMIZE, SC_MINIMIZE, or SC_RESTORE.
Private Function CodeOf(ByVal Style As LongLong, ByVal Which As Long) As Long
    CodeOf = &HF060&
    If Which = 9 Then CodeOf = IIf((Style And &H1000000) <> 0, &HF120&, &HF030&)
    If Which = 8 Then CodeOf = IIf((Style And &H20000000) <> 0, &HF120&, &HF020&)
End Function

' The button is held down, on Which. True: it was let go there.
Private Function HoldButton(ByVal hWnd As LongLong, ByVal Which As Long) As Boolean
    Dim m(0 To 5) As LongLong, k As MdiKid, over As Boolean, r(0 To 3) As Long, n As Long
    Set k = MdiClient.KidAt(hWnd)
    If k Is Nothing Then Set k = New MdiKid
    k.Pressed = Which
    PaintAgain hWnd
    Win32.SetCapture hWnd
    over = True
    Do While NextMessage(hWnd, m, n, True)
        If n >= 512 And n <= 521 Then
            Win32.GetWindowRect hWnd, VarPtr(r(0))
            over = (CaptionHit(hWnd, mX - r(0), mY - r(1)) = Which)
            If k.Pressed <> IIf(over, Which, 0) Then k.Pressed = IIf(over, Which, 0): PaintAgain hWnd
            If n = 514 Then HoldButton = over: Exit Do
        ElseIf n = 256 Or n = 257 Then                                ' (keys do nothing here)
        Else
            Win32.DispatchMessageW VarPtr(m(0))
        End If
        If Win32.GetCapture() <> hWnd Then Exit Do
    Loop
    k.Pressed = 0
    If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
    If Win32.IsWindowVisible(hWnd) <> 0 Then PaintAgain hWnd Else HoldButton = False
End Function

' The next message into M, its number into N; mX, mY becomes the place of one of the mouse. False: the program ends, or the window
' is gone or (Holds) has not got the mouse any more.
Private Function NextMessage(ByVal hWnd As LongLong, M() As LongLong, ByRef N As Long, ByVal Holds As Boolean) As Boolean
    Dim p(0 To 1) As Long, r As Long
    Do While Win32.PeekMessageW(VarPtr(M(0)), 0, 0, 0, 1) = 0
        If Holds And Win32.GetCapture() <> hWnd Or Win32.IsWindow(hWnd) = 0 Then Exit Function
        Win32.WaitMessage
    Loop
    N = M(1) And &HFFFFFFFF^
    If N = 18 Then r = Win32.PostMessageW(hWnd, 18, M(2), 0): Exit Function    ' WM_QUIT stays for the program's own loop
    If N >= 512 And N <= 521 Then
        p(0) = PlaceOf(M(3), 1): p(1) = PlaceOf(M(3), 65536)
        Win32.ClientToScreen M(0), VarPtr(p(0))
        mX = p(0): mY = p(1)
    End If
    NextMessage = True
End Function

' ---------------------------------------------------------------- commands

' WM_SYSCOMMAND: True when it was one for the frame.
Public Function CaptionCommand(ByVal hWnd As LongPtr, ByVal W As LongPtr, ByVal L As LongPtr) As Boolean
    Dim s As LongLong, r As Long, b(0 To 3) As Long, p(0 To 3) As Long
    s = StyleOf(hWnd)
    CaptionCommand = True
    Select Case W And &HFFF0&
    Case &HF000&: If (s And &H21040000) = &H40000 Then Drag hWnd, W And 15, False
    Case &HF010&: If (s And &H1000000) = 0 Then Drag hWnd, W And 15, True
    Case &HF020&: r = Win32.ShowWindow(hWnd, 6)
    Case &HF030&: r = Win32.ShowWindow(hWnd, 3)
    Case &HF120&: r = Win32.ShowWindow(hWnd, 9)
    Case &HF060&: r = Win32.PostMessageW(hWnd, 16, 0, 0)
    Case &HF090&, &HF100&                                             ' SC_MOUSEMENU, SC_KEYMENU
        If (W And &HFFF0&) = &HF100& And L <> 45 Then CaptionCommand = False: Exit Function
        If (s And &H1000000) <> 0 And L = 45 Then MenuBars.MenuBarKey Win32.GetAncestor(hWnd, 1), 274, &HF100&, 45: Exit Function      ' (it is in the bar)
        If (s And &H80000) = 0 Then Exit Function
        Win32.GetWindowRect hWnd, VarPtr(p(0))
        p(1) = p(1) + FrameWide() + Win32.GetSystemMetrics(4)
        If ButtonAt(hWnd, 3, b) Then p(0) = p(0) + b(0) - 2: p(1) = p(1) - FrameWide() - Win32.GetSystemMetrics(4) + b(3) + 3 Else p(0) = p(0) + FrameWide()
        If (W And &HFFF0&) = &HF100& Then KeyMenu hWnd, p(0), p(1) Else ShowMenu hWnd, p(0), p(1), 0
    Case Else: CaptionCommand = False
    End Select
End Function

' The window is moved or sized with the mouse or the arrow keys, until the button is let go or Enter ends it; Esc puts it back.
' Side: 1 left, 2 right, 3 top, 6 bottom, 4 5 7 8 the corners; 0: the keys do it.
Private Sub Drag(ByVal hWnd As LongLong, ByVal Side As Long, ByVal Moves As Boolean)
    Dim m(0 To 5) As LongLong, n As Long, a(0 To 3) As Long, dx As Long, dy As Long, x0 As Long, y0 As Long, byKeys As Boolean
    Dim c(0 To 3) As Long, r As Long, step1 As Long
    byKeys = (Side = 0): x0 = mX: y0 = mY
    PlaceNow hWnd, a
    Win32.GetWindowRect Win32.GetAncestor(hWnd, 1), VarPtr(c(0))
    Win32.SetCapture hWnd
    Win32.SendMessageW hWnd, 561, 0, 0                                ' WM_ENTERSIZEMOVE
    Do While NextMessage(hWnd, m, n, True)
        Select Case n
        Case 512
            If Not byKeys Then
                If mX < c(0) Then mX = c(0)                           ' the mouse counts only over the parent
                If mY < c(1) Then mY = c(1)
                If mX > c(2) Then mX = c(2)
                If mY > c(3) Then mY = c(3)
                dx = mX - x0: dy = mY - y0
                Pull hWnd, a, Side, Moves, dx, dy
            End If
        Case 514: Exit Do
        Case 513 To 521
        Case 256, 260                                                 ' WM_KEYDOWN
            step1 = IIf(Win32.GetKeyState(17) < 0, 1, 8)
            Select Case m(2)
            Case 13: Exit Do
            Case 27: Pull hWnd, a, Side, Moves, 0, 0: Exit Do
            Case 37 To 40
                If Not Moves Then
                    r = Side
                    Side = SideOf(Side, m(2))
                    If Side <> r Then step1 = 0                       ' (it only takes hold of that side)
                End If
                If m(2) = 37 Then dx = dx - step1
                If m(2) = 39 Then dx = dx + step1
                If m(2) = 38 Then dy = dy - step1
                If m(2) = 40 Then dy = dy + step1
                Pull hWnd, a, Side, Moves, dx, dy
            End Select
        Case 257, 261, 258, 262
        Case Else: Win32.DispatchMessageW VarPtr(m(0))
        End Select
        If Win32.GetCapture() <> hWnd Then Exit Do
    Loop
    If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
    Win32.SendMessageW hWnd, 562, 0, 0                                ' WM_EXITSIZEMOVE
End Sub

' The side that an arrow key takes hold of: with one side already, the corner between them.
Private Function SideOf(ByVal Side As Long, ByVal Key As LongLong) As Long
    Dim x As Long, y As Long
    x = Side Mod 3: y = Side \ 3
    If x = 0 Then If Key = 37 Then x = 1 Else If Key = 39 Then x = 2
    If y = 0 Then If Key = 38 Then y = 1 Else If Key = 40 Then y = 2
    SideOf = x + 3 * y
End Function

' Its place in its parent: left, top, width, height.
Private Sub PlaceNow(ByVal hWnd As LongLong, A() As Long)
    Win32.GetWindowRect hWnd, VarPtr(A(0))
    A(2) = A(2) - A(0): A(3) = A(3) - A(1)
    Win32.ScreenToClient Win32.GetAncestor(hWnd, 1), VarPtr(A(0))
End Sub

' It stood at A, and its Side (or all of it) is Dx, Dy away from there now.
Private Sub Pull(ByVal hWnd As LongLong, A() As Long, ByVal Side As Long, ByVal Moves As Boolean, ByVal Dx As Long, ByVal Dy As Long)
    Dim m(0 To 4) As LongLong, p As LongLong, x As Long, y As Long, w As Long, h As Long, r As Long, now1(0 To 3) As Long, e(0 To 3) As Long
    x = A(0): y = A(1): w = A(2): h = A(3)
    If Moves Then
        x = x + Dx: y = y + Dy
    Else
        p = VarPtr(m(0))                                              ' MINMAXINFO
        MemLong(p + 24) = Win32.GetSystemMetrics(34): MemLong(p + 28) = Win32.GetSystemMetrics(35)      ' SM_CXMINTRACK
        MemLong(p + 32) = Win32.GetSystemMetrics(59): MemLong(p + 36) = Win32.GetSystemMetrics(60)      ' SM_CXMAXTRACK
        Win32.SendMessageW hWnd, 36, 0, p
        If Side Mod 3 = 1 Then w = w - Dx
        If Side Mod 3 = 2 Then w = w + Dx
        If Side \ 3 = 1 Then h = h - Dy
        If Side \ 3 = 2 Then h = h + Dy
        w = Within(w, MemLong(p + 24), MemLong(p + 32)): h = Within(h, MemLong(p + 28), MemLong(p + 36))
        If Side Mod 3 = 1 Then x = A(0) + A(2) - w
        If Side \ 3 = 1 Then y = A(1) + A(3) - h
    End If
    ' WM_MOVING or WM_SIZING, with the rectangle on the screen: the program may change it
    now1(0) = 0: now1(1) = 0
    Win32.ClientToScreen Win32.GetAncestor(hWnd, 1), VarPtr(now1(0))
    e(0) = x + now1(0): e(1) = y + now1(1): e(2) = e(0) + w: e(3) = e(1) + h
    If Win32.SendMessageW(hWnd, IIf(Moves, 534, 532), IIf(Moves, 9, Side), VarPtr(e(0))) <> 0 Then
        x = e(0) - now1(0): y = e(1) - now1(1): w = e(2) - e(0): h = e(3) - e(1)
    End If
    PlaceNow hWnd, now1
    If x = now1(0) And y = now1(1) And w = now1(2) And h = now1(3) Then Exit Sub
    r = Win32.SetWindowPos(hWnd, 0, x, y, w, h, 20)                   ' SWP_NOZORDER, NOACTIVATE
    r = Win32.UpdateWindow(hWnd)
End Sub

Private Function Within(ByVal Value As Long, ByVal Least As Long, ByVal Most As Long) As Long
    Within = Value
    If Value > Most And Most > 0 Then Within = Most
    If Within < Least Then Within = Least
End Function

' ---------------------------------------------------------------- the window's own menu

' The menu, made at the first use.
Public Function CaptionMenu(ByVal hWnd As LongPtr) As LongPtr
    Dim k As MdiKid, m As LongLong
    Set k = MdiClient.KidAt(hWnd)
    If k Is Nothing Then Exit Function
    If k.Menu = 0 Then
        m = MenuBars.CreatePopupMenu()
        MenuBars.MenuAt(m).IsSystem = True
        AddTo m, "&Restore", &HF120&, 9
        AddTo m, "&Move", &HF010&, 0
        AddTo m, "&Size", &HF000&, 0
        AddTo m, "Mi&nimize", &HF020&, 11
        AddTo m, "Ma&ximize", &HF030&, 10
        AddTo m, "", 0, 0
        AddTo m, "&Close" & vbTab & "Ctrl+F4", &HF060&, 8
        AddTo m, "", 0, 0
        AddTo m, "Nex&t" & vbTab & "Ctrl+F6", &HF040&, 0
        k.Menu = m
    End If
    CaptionMenu = k.Menu
    MenuStates hWnd, k.Menu
End Function

Private Sub AddTo(ByVal Menu As LongLong, ByVal Text As String, ByVal Id As Long, ByVal Picture As Long)
    Dim m(0 To 9) As LongLong, p As LongLong, r As Long               ' MENUITEMINFOW
    p = VarPtr(m(0))
    MemLong(p) = 80: MemLong(p + 4) = &H1C2                           ' MIIM_ID, STRING, BITMAP, FTYPE
    If Text = "" Then MemLong(p + 8) = &H800                          ' MFT_SEPARATOR
    MemLong(p + 16) = Id
    m(7) = StrPtr(Text): m(9) = Picture
    r = MenuBars.InsertMenuItemW(Menu, 100, 1, p)
End Sub

' What the window can do now.
Public Sub MenuStates(ByVal hWnd As LongPtr, ByVal Menu As LongPtr)
    Dim s As LongLong, small As Boolean, big As Boolean
    s = StyleOf(hWnd)
    small = (s And &H20000000) <> 0: big = (s And &H1000000) <> 0
    Allow Menu, &HF120&, small Or big
    Allow Menu, &HF010&, Not big
    Allow Menu, &HF000&, Not big And Not small And (s And &H40000) <> 0
    Allow Menu, &HF020&, Not small And (s And &H20000) <> 0
    Allow Menu, &HF030&, Not big And (s And &H10000) <> 0
    MenuBars.SetMenuDefaultItem Menu, IIf(small, &HF120&, &HF060&), 0
End Sub

Private Sub Allow(ByVal Menu As LongLong, ByVal Id As Long, ByVal IsSo As Boolean)
    Dim r As Long
    r = MenuBars.EnableMenuItem(Menu, Id, IIf(IsSo, 0, 3))
End Sub

Private Sub ShowMenu(ByVal hWnd As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Flags As Long)
    Dim r As Long, m As LongLong
    m = CaptionMenu(hWnd)
    If m = 0 Then Exit Sub
    r = MenuBars.TrackPopupMenu(m, 256 Or Flags, X, Y, 0, hWnd, 0)    ' TPM_RETURNCMD
    If r <> 0 Then r = Win32.PostMessageW(hWnd, 274, r, 0)
End Sub

' The own menu by key. After Esc the icon is still chosen, like the title of a bar: a second Esc ends it, Up, Down, Enter and Space open the menu
' again, Left and Right go to the bar of the frame, and a letter is one for that bar.
Private Sub KeyMenu(ByVal hWnd As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim key As Long, isOpen As Boolean, root As LongLong
    Do
        ShowMenu hWnd, X, Y, MenuBars.BY_KEY
        key = MenuBars.MenuEndKey
        isOpen = (key <> 27)
        If key = 27 Then key = KeyAfter(hWnd)
    Loop While key = 40
    root = Win32.GetAncestor(hWnd, 2)                                 ' GA_ROOT
    If key = 0 Or MenuBars.GetMenu(root) = 0 Then Exit Sub
    If key < 0 Then Win32.SendMessageW root, 274, &HF100&, -key: Exit Sub
    MenuBars.MenuBarFrom root, key = 37, isOpen
End Sub

' What comes after Esc: 40 the menu again, 37 or 39, a letter as a negative number, 0 when it is over.
Private Function KeyAfter(ByVal hWnd As LongLong) As Long
    Dim m(0 To 5) As LongLong, n As Long, active As LongLong
    active = Win32.GetActiveWindow()
    Do While NextMessage(hWnd, m, n, False)
        Select Case n
        Case 256, 260
            Select Case m(2)
            Case 27, 18, 121, 9: Exit Function                        ' Esc, Alt, F10, Tab
            Case 13, 32, 38, 40: KeyAfter = 40: Exit Function
            Case 37, 39: KeyAfter = m(2): Exit Function
            Case Else: Win32.TranslateMessage VarPtr(m(0))
            End Select
        Case 258, 262: KeyAfter = -(m(2) And 65535): Exit Function
        Case 257, 261
        Case Else
            Win32.DispatchMessageW VarPtr(m(0))
            If (n >= 513 And n <= 521 And n <> 514) Or (n >= 161 And n <= 169 And n <> 162) Then Exit Function      ' (a click)
            If Win32.GetActiveWindow() <> active Then Exit Function
        End Select
    Loop
End Function

' The window is gone.
Public Sub CaptionGone(ByVal Kid As MdiKid)
    If Kid.Menu <> 0 Then Kid.Menu = MenuBars.DestroyMenu(Kid.Menu) * 0
End Sub
