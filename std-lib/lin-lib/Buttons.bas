Attribute VB_Name = "Buttons"
' Windows' BUTTON class with the classic look: push buttons, check boxes, radio buttons, group boxes and those that the parent draws.
Option Explicit

Private Const PUSHED As Long = 4           ' State (1 and 2 are the check)
Private Const FOCUSED As Long = 8
Private Const HELD As Long = &H20          ' pressed by the mouse or the space bar, until that is let go
Private Const BY_MOUSE As Long = &H40
Private Const CLICKING As Long = &H100     ' BM_CLICK runs
Private Const NO_CLICK As Long = &H200     ' the focus comes by a press: a radio button does not say it was clicked

Private Const KIND_CHECK As Long = 2       ' Windows' BS_ kinds
Private Const KIND_AUTOCHECK As Long = 3
Private Const KIND_RADIO As Long = 4
Private Const KIND_3STATE As Long = 5
Private Const KIND_AUTO3STATE As Long = 6
Private Const KIND_GROUP As Long = 7
Private Const KIND_AUTORADIO As Long = 9
Private Const KIND_OWNERDRAW As Long = 11
Private Const BS_LEFTTEXT As Long = &H20
Private Const BS_PUSHLIKE As Long = &H1000
Private Const BS_MULTILINE As Long = &H2000
Private Const BS_NOTIFY As Long = &H4000
Private Const BS_FLAT As Long = &H8000&
Private Const WS_DISABLED As Long = &H8000000
Private Const WS_VISIBLE As Long = &H10000000
Private Const WS_GROUP As Long = &H20000

Private Const DT_CALCRECT As Long = 1024
Private Const DT_HIDEPREFIX As Long = &H100000
Private Const COLOR_GRAYTEXT As Long = 17
Private Const COLOR_BTNTEXT As Long = 18
Private Const COLOR_SHADOW As Long = 16
Private Const COLOR_WHITE As Long = 20

' The object of a window; Nothing before it is made and after it is gone.
Private Function DataOf(ByVal hWnd As LongPtr) As ButtonData
    Dim d As ButtonData
    MemLongLong(VarPtr(d)) = Win32.GetWindowLongPtrW(hWnd, 0)
    Set DataOf = d
    MemLongLong(VarPtr(d)) = 0
End Function

Private Sub Create(ByVal hWnd As LongPtr)
    Dim d As ButtonData
    Set d = New ButtonData
    Win32.SetWindowLongPtrW hWnd, 0, ObjPtr(d)
    MemLongLong(VarPtr(d)) = 0                     ' (the window holds it now)
End Sub

Public Function ButtonProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim d As ButtonData, gone As ButtonData, style As Long, kind As Long, paint(0 To 8) As LongLong, dc As LongLong
    Set d = DataOf(hWnd)
    If d Is Nothing Then
        If Msg = 129 Then                          ' WM_NCCREATE
            Create hWnd
            style = StyleOf(hWnd)
            If (style And 15) = 8 Then Win32.SetWindowLongPtrW hWnd, -16, style - 8  ' BS_USERBUTTON is a push button
        End If
        ButtonProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Exit Function
    End If
    style = StyleOf(hWnd): kind = style And 15
    Select Case Msg
    Case 15                                        ' WM_PAINT
        dc = Win32.BeginPaint(hWnd, VarPtr(paint(0)))
        Draw hWnd, d, dc, 1
        Win32.EndPaint hWnd, VarPtr(paint(0))
    Case 792: Draw hWnd, d, W, 1                   ' WM_PRINTCLIENT
    Case 20                                        ' WM_ERASEBKGND: painting does it
        If kind = KIND_OWNERDRAW Then Ground hWnd, W, &H135
        ButtonProc = 1
    Case 10: Redraw hWnd, d, 1                     ' WM_ENABLE
    Case 48                                        ' WM_SETFONT
        d.Font = W
        If L <> 0 Then Win32.InvalidateRect hWnd, 0, 1
    Case 49: ButtonProc = d.Font                   ' WM_GETFONT
    Case 135: ButtonProc = DialogCode(kind)        ' WM_GETDLGCODE
    Case 7                                         ' WM_SETFOCUS
        d.State = d.State Or FOCUSED
        Redraw hWnd, d, 4
        If style And BS_NOTIFY Then Tell hWnd, 6
        ' (one that is off says it was clicked)
        If kind = KIND_RADIO Or kind = KIND_AUTORADIO Then If (d.State And (NO_CLICK Or 1)) = 0 Then Tell hWnd, 0
    Case 8                                         ' WM_KILLFOCUS: the space bar held is a click, the mouse not
        If d.State And BY_MOUSE Then Win32.SendMessageW hWnd, 243, 0, 0
        LetGo hWnd, d
        d.State = d.State And Not FOCUSED
        Redraw hWnd, d, 4
        If style And BS_NOTIFY Then Tell hWnd, 7
    Case 513: Press hWnd, d, BY_MOUSE, L            ' WM_LBUTTONDOWN
    Case 515                                       ' WM_LBUTTONDBLCLK
        If kind = KIND_RADIO Or kind = KIND_OWNERDRAW Or (style And BS_NOTIFY) <> 0 Then Tell hWnd, 5 Else Press hWnd, d, BY_MOUSE, L
    Case 512                                       ' WM_MOUSEMOVE
        If d.State And BY_MOUSE Then Win32.SendMessageW hWnd, 243, -CLng(IsInside(hWnd, L)), 0
    Case 514: If d.State And BY_MOUSE Then LetGo hWnd, d                          ' WM_LBUTTONUP
    Case 533                                       ' WM_CAPTURECHANGED (it may take it again)
        If (d.State And HELD) <> 0 And L <> hWnd Then
            If d.State And BY_MOUSE Then Win32.SendMessageW hWnd, 243, 0, 0
            d.State = d.State And Not (HELD Or BY_MOUSE)
        End If
    Case 256                                       ' WM_KEYDOWN
        If (d.State And BY_MOUSE) = 0 And (style And WS_DISABLED) = 0 Then
            If W = 32 Then Press hWnd, d, 0, 0 Else Cancel hWnd, d
        End If
        ButtonProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
    Case 257, 261                                  ' WM_KEYUP, WM_SYSKEYUP
        If (d.State And BY_MOUSE) = 0 Then If W = 32 Then LetGo hWnd, d Else If W <> 9 Then Cancel hWnd, d
        ButtonProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
    Case 258                                       ' WM_CHAR
        If kind = KIND_CHECK Or kind = KIND_AUTOCHECK Then If (d.State And BY_MOUSE) = 0 Then TypeSign hWnd, d, W, kind
    Case 240: ButtonProc = d.State And 3           ' BM_GETCHECK
    Case 241: SetCheck hWnd, d, kind, W            ' BM_SETCHECK
    Case 242: ButtonProc = d.State And 255         ' BM_GETSTATE
    Case 243                                       ' BM_SETSTATE
        If ((d.State And PUSHED) <> 0) <> (W <> 0) Then d.State = d.State Xor PUSHED: Redraw hWnd, d, 2
    Case 244                                       ' BM_SETSTYLE
        Win32.SetWindowLongPtrW hWnd, -16, (style And &HFFFF0000) Or (W And 65535)
        If L <> 0 Then Win32.InvalidateRect hWnd, 0, 1
    Case 245                                       ' BM_CLICK
        If (d.State And CLICKING) <> 0 Or (style And WS_DISABLED) <> 0 Then Exit Function
        d.State = d.State Or CLICKING
        Win32.SendMessageW hWnd, 513, 0, 0
        Win32.SendMessageW hWnd, 514, 0, 0
        d.State = d.State And Not CLICKING
    Case 246: ButtonProc = d.Image                 ' BM_GETIMAGE
    Case 247                                       ' BM_SETIMAGE
        ButtonProc = d.Image
        d.Image = L
    Case Else
        ButtonProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Select Case Msg
        Case 12, 125, &H128: Redraw hWnd, d, 1     ' WM_SETTEXT, WM_STYLECHANGED, WM_UPDATEUISTATE
        Case 132: If kind = KIND_GROUP Then ButtonProc = -1                          ' WM_NCHITTEST: the mouse goes through it
        Case 130                                   ' WM_NCDESTROY
            Win32.SetWindowLongPtrW hWnd, 0, 0
            MemLongLong(VarPtr(gone)) = ObjPtr(d)  ' (let go at the end of this procedure)
        End Select
    End Select
End Function

Private Function StyleOf(ByVal hWnd As LongPtr) As Long
    StyleOf = SignedLow(Win32.GetWindowLongPtrW(hWnd, -16))
End Function

Private Function SignedLow(ByVal V As LongLong) As Long
    SignedLow = MemLong(VarPtr(V))
End Function

Private Function DialogCode(ByVal Kind As Long) As Long
    Select Case Kind
    Case 0, 8, 10: DialogCode = &H2020             ' DLGC_BUTTON, DLGC_UNDEFPUSHBUTTON
    Case 1: DialogCode = &H2010                    ' DLGC_DEFPUSHBUTTON
    Case KIND_RADIO, KIND_AUTORADIO: DialogCode = &H2040
    Case KIND_GROUP: DialogCode = &H100            ' DLGC_STATIC
    Case Else: DialogCode = &H2000
    End Select
End Function

Private Function IsInside(ByVal hWnd As LongPtr, ByVal L As LongPtr) As Boolean
    Dim r(0 To 3) As Long, x As Long, y As Long
    Win32.GetClientRect hWnd, VarPtr(r(0))
    x = MemInteger(VarPtr(L)): y = MemInteger(VarPtr(L) + 2)
    If x >= 0 And y >= 0 And x < r(2) And y < r(3) Then IsInside = True
End Function

' Sends WM_COMMAND to the parent.
Private Sub Tell(ByVal hWnd As LongPtr, ByVal Code As Long)
    Win32.SendMessageW Win32.GetAncestor(hWnd, 1), 273, (Win32.GetWindowLongPtrW(hWnd, -12) And 65535) Or Code * 65536, hWnd
End Sub

' The mouse button or the space bar went down.
Private Sub Press(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal How As Long, ByVal L As LongPtr)
    Dim inside As Boolean, was As Long
    was = D.State
    If How <> 0 Then inside = IsInside(hWnd, L) Else inside = True
    D.State = was Or HELD Or How Or NO_CLICK
    If (was And HELD) = 0 Then
        Win32.SetCapture hWnd
        Win32.SetFocus hWnd
    End If
    D.State = D.State And Not NO_CLICK
    Win32.SendMessageW hWnd, 243, -CLng(inside), 0
End Sub

' It is no longer pressed; when it was till now, that is a click.
Private Sub LetGo(ByVal hWnd As LongPtr, ByVal D As ButtonData)
    Dim was As Long
    was = D.State
    If was And PUSHED Then Win32.SendMessageW hWnd, 243, 0, 0
    If was And HELD Then
        D.State = D.State And Not (HELD Or BY_MOUSE)
        If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
    End If
    If was And PUSHED Then Act hWnd, D, StyleOf(hWnd) And 15
End Sub

' No longer pressed, and no click.
Private Sub Cancel(ByVal hWnd As LongPtr, ByVal D As ButtonData)
    Win32.SendMessageW hWnd, 243, 0, 0
    LetGo hWnd, D
End Sub

' What a click does: the automatic kinds change their check, and the parent hears of it.
Private Sub Act(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Kind As Long)
    Select Case Kind
    Case KIND_AUTOCHECK: Win32.SendMessageW hWnd, 241, 1 - (D.State And 1), 0
    Case KIND_AUTO3STATE: Win32.SendMessageW hWnd, 241, ((D.State And 3) + 1) Mod 3, 0
    Case KIND_AUTORADIO: ChooseOne hWnd
    End Select
    Tell hWnd, 0
End Sub

' An automatic radio button goes on, and the others of its group off: a group begins at a window with WS_GROUP and goes to the next of these;
' the last windows of the parent and its first ones are one group when no such window is between them.
Private Sub ChooseOne(ByVal hWnd As LongPtr)
    Dim h As LongLong, first As LongLong
    first = hWnd
    Do Until StyleOf(first) And WS_GROUP
        first = Beside(first, 3, 1)                ' GW_HWNDPREV, GW_HWNDLAST
        If first = hWnd Then Exit Do
    Loop
    h = first
    Do
        If h = hWnd Then
            Win32.SendMessageW h, 241, 1, 0
        ElseIf (StyleOf(h) And (WS_VISIBLE Or WS_DISABLED)) = WS_VISIBLE Then
            If Win32.SendMessageW(h, 135, 0, 0) And &H40 Then Win32.SendMessageW h, 241, 0, 0                                ' DLGC_RADIOBUTTON
        End If
        h = Beside(h, 2, 0)                        ' GW_HWNDNEXT, GW_HWNDFIRST
        If h = first Then Exit Do
    Loop Until StyleOf(h) And WS_GROUP
End Sub

' The window next to this one, or, when it is the last, the one at the other end.
Private Function Beside(ByVal hWnd As LongPtr, ByVal Way As Long, ByVal Other As Long) As LongPtr
    Beside = Win32.GetWindow(hWnd, Way)
    If Beside = 0 Then Beside = Win32.GetWindow(hWnd, Other)
End Function

' + and = switch a check box on, - off.
Private Sub TypeSign(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Char As Long, ByVal Kind As Long)
    Dim plus As Boolean
    If Char = 43 Or Char = 61 Then plus = True Else If Char <> 45 Then Exit Sub
    If plus <> ((D.State And 3) = 0) Then Exit Sub
    If Kind = KIND_AUTOCHECK Then
        Win32.SetFocus hWnd
        LetGo hWnd, D
    End If
    Act hWnd, D, Kind
End Sub

Private Sub SetCheck(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Kind As Long, ByVal Value As LongLong)
    Dim most As Long, style As LongLong
    Select Case Kind
    Case KIND_CHECK, KIND_AUTOCHECK, KIND_RADIO, KIND_AUTORADIO: most = 1
    Case KIND_3STATE, KIND_AUTO3STATE: most = 2
    Case Else: Exit Sub
    End Select
    If Value < 0 Or Value > most Then Value = most
    If Kind = KIND_RADIO Or Kind = KIND_AUTORADIO Then
        style = Win32.GetWindowLongPtrW(hWnd, -16) And Not &H10000^                  ' WS_TABSTOP: Tab goes to the one that is on
        If Value <> 0 Then style = style Or &H10000^
        Win32.SetWindowLongPtrW hWnd, -16, style
    End If
    If (D.State And 3) = Value Then Exit Sub
    D.State = (D.State And Not 3&) Or Value
    Redraw hWnd, D, 1
End Sub

' ---------------------------------------------------------------- its picture

' Draws it at once, as Windows does. Action: what changed, for DRAWITEMSTRUCT: 1 all, 2 it is pressed or not, 4 the focus.
Private Sub Redraw(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Action As Long)
    Dim dc As LongLong
    If Win32.IsWindowVisible(hWnd) = 0 Then Exit Sub
    dc = Win32.GetDC(hWnd)
    Draw hWnd, D, dc, Action
    Win32.ReleaseDC hWnd, dc
End Sub

Private Sub Draw(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Dc As LongLong, ByVal Action As Long)
    Dim style As Long, was As Long, r(0 To 3) As Long, text As String, n As Long
    ' (the underlines of the access keys are hidden: WM_QUERYUISTATE)
    style = (StyleOf(hWnd) And Not DT_HIDEPREFIX) Or (Win32.SendMessageW(hWnd, &H129, 0, 0) And 2) * (DT_HIDEPREFIX \ 2)
    was = Win32.SaveDC(Dc)
    If D.Font <> 0 Then Win32.SelectObject Dc, D.Font
    If (Win32.GetWindowLongPtrW(hWnd, -20) And &H2000) <> 0 And (style And 15) <> KIND_OWNERDRAW Then Win32.SetTextAlign Dc, 256       ' TA_RTLREADING
    Win32.GetClientRect hWnd, VarPtr(r(0))
    n = Win32.GetWindowTextLengthW(hWnd)
    If n > 0 Then
        text = String$(n, vbNullChar)
        Win32.GetWindowTextW hWnd, StrPtr(text), n + 1
    End If
    Select Case style And 15
    Case 0, 1, 8: DrawPush hWnd, D, Dc, style, r, text
    Case KIND_CHECK To KIND_AUTO3STATE, KIND_AUTORADIO
        If style And BS_PUSHLIKE Then DrawPush hWnd, D, Dc, style, r, text Else DrawBox hWnd, D, Dc, style, r, text
    Case KIND_GROUP: DrawGroup hWnd, Dc, style, r, text
    Case KIND_OWNERDRAW: AskParent hWnd, D, Dc, style, r, Action
    Case Else: Ground hWnd, Dc, &H138
    End Select
    Win32.RestoreDC Dc, was
End Sub

' WM_CTLCOLORBTN, WM_CTLCOLORSTATIC: the parent chooses the colors of the text and the brush of the ground.
Private Function GroundBrush(ByVal hWnd As LongPtr, ByVal Dc As LongLong, ByVal Msg As Long) As LongLong
    Win32.SetTextColor Dc, Win32.GetSysColor(COLOR_BTNTEXT)
    GroundBrush = Win32.SendMessageW(Win32.GetAncestor(hWnd, 1), Msg, Dc, hWnd)
End Function

Private Sub Ground(ByVal hWnd As LongPtr, ByVal Dc As LongLong, ByVal Msg As Long)
    Dim r(0 To 3) As Long
    Win32.GetClientRect hWnd, VarPtr(r(0))
    Win32.FillRect Dc, VarPtr(r(0)), GroundBrush(hWnd, Dc, Msg)
End Sub

Private Sub AskParent(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Dc As LongLong, ByVal Style As Long, R() As Long, ByVal Action As Long)
    Dim i(0 To 7) As LongLong, p As LongLong, hidden As Long                         ' DRAWITEMSTRUCT
    GroundBrush hWnd, Dc, &H135
    p = VarPtr(i(0))
    MemLong(p) = 4                                                                   ' ODT_BUTTON
    MemLong(p + 4) = Win32.GetWindowLongPtrW(hWnd, -12)
    MemLong(p + 12) = Action
    hidden = Win32.SendMessageW(hWnd, &H129, 0, 0)                                   ' WM_QUERYUISTATE
    MemLong(p + 16) = (D.State And PUSHED) \ 4 Or (Style And WS_DISABLED) \ &H2000000 Or (D.State And FOCUSED) * 2 _
        Or (hidden And 2) * 128 Or (hidden And 1) * 512                              ' ODS_SELECTED, _DISABLED, _FOCUS, _NOACCEL, _NOFOCUSRECT
    i(3) = hWnd
    i(4) = Dc
    MemCopy p + 40, VarPtr(R(0)), 16
    Win32.SendMessageW Win32.GetAncestor(hWnd, 1), 43, MemLong(p + 4), p
End Sub

Private Sub DrawPush(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Dc As LongLong, ByVal Style As Long, R() As Long, ByVal Text As String)
    Dim down As Long, look As Long, t(0 To 3) As Long, flags As Long, brush As LongLong, theme As Long
    brush = GroundBrush(hWnd, Dc, &H135)
    down = (D.State And PUSHED) \ 4
    If ProjectStyled <> 0 Then theme = WindowLook(hWnd)
    If theme <> LOOK_CLASSIC Then
        Win32.FillRect Dc, VarPtr(R(0)), brush
        look = 1
        If (Style And 15) = 1 Then look = 5
        If down = 1 Or (D.State And 3) <> 0 Then look = 3
        If Style And WS_DISABLED Then look = 4
        DrawStyled hWnd, Dc, "Button", 1, look, VarPtr(R(0))
        GlyphShrink R, 3
        Win32.IntersectClipRect Dc, R(0), R(1), R(2), R(3)
        Win32.SetTextColor Dc, LookColor(theme, IIf(look = 4, LC_OFFTEXT, LC_TEXT))
        Win32.SetBkMode Dc, 1
        flags = PlaceText(Dc, Style, R, Text, 1, t)
        WriteText Dc, Style And Not WS_DISABLED, Text, t, flags, 0, False
        If Text = "" Or Not ShowsFocus(hWnd, D) Then Exit Sub
        Win32.SetTextColor Dc, 0: Win32.SetBkColor Dc, vbWhite
        Win32.DrawFocusRect Dc, VarPtr(R(0))
        Exit Sub
    End If
    If down Then look = GLYPH_PUSHED
    If Style And BS_FLAT Then look = look Or GLYPH_FLAT
    If D.State And 3 Then look = look Or GLYPH_CHECKED
    If (Style And 15) = 1 Then
        If down = 1 And (look And GLYPH_FLAT) = 0 Then
            ' the default button gets a flat border while it is pressed
            GlyphFrame Dc, R, 6, 6
            GlyphFrame Dc, R, COLOR_SHADOW, COLOR_SHADOW
            GlyphFill Dc, R(0), R(1), R(2), R(3), 15
            GlyphShrink R, 1
        Else
            GlyphFrame Dc, R, 6, 6
            GlyphButton Dc, R, look
        End If
    Else
        GlyphButton Dc, R, look
    End If
    Win32.IntersectClipRect Dc, R(0), R(1), R(2), R(3)
    Win32.SetTextColor Dc, Win32.GetSysColor(COLOR_BTNTEXT)
    Win32.SetBkMode Dc, 1                                                            ' TRANSPARENT
    R(0) = R(0) + 1: R(2) = R(2) - 1
    flags = PlaceText(Dc, Style, R, Text, 1, t)
    WriteText Dc, Style, Text, t, flags, down, (D.State And 2) <> 0 And (Style And WS_DISABLED) = 0
    If Text = "" Or Not ShowsFocus(hWnd, D) Then Exit Sub
    Win32.SetTextColor Dc, 0: Win32.SetBkColor Dc, Win32.GetSysColor(15)
    R(1) = R(1) + 1: R(3) = R(3) - 1
    Win32.DrawFocusRect Dc, VarPtr(R(0))
End Sub

' It has the focus and may show that.
Private Function ShowsFocus(ByVal hWnd As LongPtr, ByVal D As ButtonData) As Boolean
    If D.State And FOCUSED Then ShowsFocus = (Win32.SendMessageW(hWnd, &H129, 0, 0) And 1) = 0
End Function

' A check box or radio button with its text beside it.
Private Sub DrawBox(ByVal hWnd As LongPtr, ByVal D As ButtonData, ByVal Dc As LongLong, ByVal Style As Long, R() As Long, ByVal Text As String)
    Dim side As Long, look As Long, b(0 To 3) As Long, t(0 To 3) As Long, m(0 To 14) As Long, high As Long, gap As Long, wide As Long
    Dim brush As LongLong, flags As Long, theme As Long
    wide = R(2)
    If ProjectStyled <> 0 Then theme = WindowLook(hWnd)
    brush = GroundBrush(hWnd, Dc, &H138)
    Win32.FillRect Dc, VarPtr(R(0)), brush
    side = GlyphSide(Dc)
    Win32.GetTextMetricsW Dc, VarPtr(m(0))
    Win32.GetTextExtentPoint32W Dc, StrPtr("0"), 1, VarPtr(t(0))
    gap = t(0) \ 2 + 1
    ' the box stands in the middle of a line of one and a quarter of the font's height
    high = m(0) + m(0) \ 4
    Select Case Style And &HC00
    Case &H400: b(1) = (high - side) \ 2
    Case &H800: b(1) = R(3) - high + (high - side) \ 2
    Case Else: b(1) = (R(3) - side) \ 2
    End Select
    If Style And BS_LEFTTEXT Then b(0) = R(2) - side
    b(2) = b(0) + side: b(3) = b(1) + side
    If D.State And PUSHED Then look = GLYPH_PUSHED
    If Style And BS_FLAT Then look = look Or GLYPH_FLAT
    If Style And WS_DISABLED Then look = look Or GLYPH_OFF
    If D.State And 3 Then look = look Or GLYPH_CHECKED
    If D.State And 2 Then look = look Or GLYPH_THIRD
    If Style And BS_LEFTTEXT Then
        R(0) = 1: R(2) = R(2) - side - gap
    Else
        R(0) = side + gap: R(2) = R(2) - 1
    End If
    flags = PlaceText(Dc, Style, R, Text, 0, t)
    If theme <> LOOK_CLASSIC Then
        If Style And WS_DISABLED Then Win32.SetTextColor Dc, DimText(Win32.SetTextColor(Dc, 0), GroundOf(hWnd))
        WriteText Dc, Style And Not WS_DISABLED, Text, t, flags, 0, False
    Else
        WriteText Dc, Style, Text, t, flags, 0, False
    End If
    If t(0) < 0 Then t(0) = 0: t(2) = wide                                           ' (as Windows has it)
    If t(1) < 0 Then t(1) = 0
    If t(2) > wide Then t(2) = wide
    If t(3) > R(3) Then t(3) = R(3)
    If ShowsFocus(hWnd, D) Then If Text <> "" Then Win32.DrawFocusRect Dc, VarPtr(t(0))
    Win32.FillRect Dc, VarPtr(b(0)), brush
    If theme <> LOOK_CLASSIC Then
        theme = 1
        If D.State And PUSHED Then theme = 3
        If Style And WS_DISABLED Then theme = 4
        If D.State And 2 Then theme = theme + 8 Else If D.State And 1 Then theme = theme + 4
        DrawStyled hWnd, Dc, "Button", IIf((Style And 15) = KIND_RADIO Or (Style And 15) = KIND_AUTORADIO, 2, 3), theme, VarPtr(b(0))
        Exit Sub
    End If
    If (Style And 15) = KIND_RADIO Or (Style And 15) = KIND_AUTORADIO Then GlyphRadio Dc, b, look Else GlyphCheck Dc, b, look
End Sub

' Where the text goes in R as the style says; the flags for DrawText. Side: where it stands without such a style: 0 left, 1 in the middle.
' T: the place of the focus around the text.
Private Function PlaceText(ByVal Dc As LongLong, ByVal Style As Long, R() As Long, ByVal Text As String, ByVal Side As Long, T() As Long) As Long
    Dim flags As Long, w As Long, h As Long, p(0 To 3) As Long
    If (Style And BS_MULTILINE) = 0 Then
        flags = 32 Or 256                                                            ' DT_SINGLELINE, DT_NOCLIP
    ElseIf (Style And 15) <> KIND_GROUP Then
        flags = &H2010                                                               ' DT_EDITCONTROL, DT_WORDBREAK
    End If
    If Style And &H300 Then Side = Choose((Style And &H300) \ 256, 0, 2, 1)
    flags = flags Or (Style And DT_HIDEPREFIX) Or Choose(Side + 1, 0, 1, 2) ' DT_CENTER, DT_RIGHT (they also measure without a last blank)
    p(2) = R(2) - R(0) - 2
    p(3) = R(3) - R(1)                                                               ' (stays so when there is no width)
    Win32.DrawTextW Dc, StrPtr(Text), Len(Text), VarPtr(p(0)), flags Or DT_CALCRECT
    w = p(2) + 2: h = p(3) + 3
    Select Case Side
    Case 0: T(0) = R(0)
    Case 1: T(0) = (R(0) + R(2) - w + 2) \ 2 - 1
    Case 2: T(0) = R(2) - w
    End Select
    Select Case Style And &HC00
    Case &H400: T(1) = R(1)
    Case &H800: T(1) = R(3) - h
    Case Else: T(1) = (R(1) + R(3) - h + 2) \ 2 - 1
    End Select
    T(2) = T(0) + w: T(3) = T(1) + h
    PlaceText = flags
End Function

' The text in the colors of Dc, or in relief when it is disabled. Down: how far it is moved, on a pressed button.
' Gray: in the gray of a third state.
Private Sub WriteText(ByVal Dc As LongLong, ByVal Style As Long, ByVal Text As String, T() As Long, ByVal Flags As Long, ByVal Down As Long, _
    ByVal Gray As Boolean)
    Dim p(0 To 3) As Long, sheet As LongLong, map As LongLong, ink As Long, back As Long
    p(2) = T(2) - T(0) - 2: p(3) = T(3) - T(1) - 1
    If Gray Or (Style And WS_DISABLED) <> 0 Then
        ' the text goes on a sheet of black and white, so its letters have no soft edges
        If p(2) <= 0 Then Exit Sub
        ink = Win32.SetTextColor(Dc, 0): back = Win32.SetBkColor(Dc, 0)
        sheet = Win32.CreateCompatibleDC(Dc)
        map = Win32.SelectObject(sheet, Win32.CreateBitmap(p(2), p(3), 1, 1, 0))
        Win32.SelectObject sheet, Win32.SelectObject(Dc, Win32.GetStockObject(13))
        Win32.FillRect sheet, VarPtr(p(0)), Win32.GetStockObject(0)                  ' WHITE_BRUSH
        Win32.DrawTextW sheet, StrPtr(Text), Len(Text), VarPtr(p(0)), Flags
        If Not Gray Then Stamp Dc, T(0) + Down + 2, T(1) + Down + 2, p(2), p(3), sheet, COLOR_WHITE
        Stamp Dc, T(0) + Down + 1, T(1) + Down + 1, p(2), p(3), sheet, IIf(Gray, COLOR_GRAYTEXT, COLOR_SHADOW)
        Win32.SetTextColor Dc, ink: Win32.SetBkColor Dc, back
        Win32.DeleteObject Win32.SelectObject(sheet, map)
        Win32.DeleteDC sheet
    Else
        p(0) = T(0) + Down + 1: p(1) = T(1) + Down + 1: p(2) = p(0) + p(2): p(3) = p(1) + p(3)
        Win32.DrawTextW Dc, StrPtr(Text), Len(Text), VarPtr(p(0)), Flags
    End If
End Sub

' What is black on the sheet gets a color on Dc, the rest stays.
Private Sub Stamp(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, _
    ByVal Sheet As LongLong, ByVal Color As Long)
    Win32.SetTextColor Dc, 0
    Win32.SetBkColor Dc, vbWhite
    Win32.BitBlt Dc, X, Y, W, H, Sheet, 0, 0, &H8800C6                               ' SRCAND
    Win32.SetTextColor Dc, Win32.GetSysColor(Color)
    Win32.SetBkColor Dc, 0
    Win32.BitBlt Dc, X, Y, W, H, Sheet, 0, 0, &HEE0086                               ' SRCPAINT
End Sub

' The frame of a group box, with the text in its upper line.
Private Sub DrawGroup(ByVal hWnd As LongPtr, ByVal Dc As LongLong, ByVal Style As Long, R() As Long, ByVal Text As String)
    Dim brush As LongLong, m(0 To 14) As Long, wide As Long, t(0 To 3) As Long, g(0 To 3) As Long, flags As Long
    brush = GroundBrush(hWnd, Dc, &H138)
    wide = R(2)
    Win32.GetTextMetricsW Dc, VarPtr(m(0))
    R(1) = m(0) \ 2
    If Style And BS_FLAT Then
        GlyphFrame Dc, R, 6, 6
        GlyphFrame Dc, R, COLOR_WHITE, COLOR_WHITE
    Else
        Win32.DrawEdge Dc, VarPtr(R(0)), 6, 15                                       ' EDGE_ETCHED, BF_RECT
    End If
    If Text = "" Then Exit Sub
    R(0) = 8: R(1) = 0: R(2) = wide - 8: R(3) = m(0) + 2
    flags = PlaceText(Dc, Style, R, Text, 0, t)
    g(0) = t(0) - 1: g(2) = t(2) + 1: g(3) = R(3)
    Win32.FillRect Dc, VarPtr(g(0)), brush
    WriteText Dc, Style, Text, t, flags, 0, False
End Sub
