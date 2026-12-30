Attribute VB_Name = "Styles"
' The look of today (VisualStyles=1) for this system's controls: flat faces, thin lines, marks with soft edges. Without the setting nothing
' of this is in a program. SetWindowTheme gives one window another look, with the names that Windows has for it.
Option Explicit

Public Const LOOK_CLASSIC As Long = 0
Public Const LOOK_LIGHT As Long = 1
Public Const LOOK_DARK As Long = 2

Public Const LC_FACE As Long = 0           ' the colors of a look: a button
Public Const LC_LINE As Long = 1
Public Const LC_DOWN As Long = 2           ' pressed
Public Const LC_OFF As Long = 3            ' disabled, and its line
Public Const LC_OFFLINE As Long = 4
Public Const LC_TEXT As Long = 5
Public Const LC_OFFTEXT As Long = 6
Public Const LC_ACCENT As Long = 7
Public Const LC_BOX As Long = 8            ' a check box, and its line
Public Const LC_BOXLINE As Long = 9
Public Const LC_TRACK As Long = 10         ' a scroll bar
Public Const LC_THUMB As Long = 11
Public Const LC_HELD As Long = 12
Public Const LC_ARROW As Long = 13
Public Const LC_OFFARROW As Long = 14
Public Const LC_MENU As Long = 15          ' a menu, its line, the chosen item, a gray one
Public Const LC_MENULINE As Long = 16
Public Const LC_MENULIT As Long = 17
Public Const LC_MENUOFF As Long = 18

Private Const THEME As String = "UBE.Theme"

' ---------------------------------------------------------------- which look a window has

Public Function WindowLook(ByVal hWnd As LongLong) As Long
    If ProjectStyled = 0 Then Exit Function
    WindowLook = LOOK_LIGHT
    If hWnd <> 0 Then
        Select Case Win32.GetPropW(hWnd, StrPtr(THEME))
        Case 1: WindowLook = LOOK_CLASSIC
        Case 2: WindowLook = LOOK_DARK
        End Select
    End If
End Function

Public Function StylesOn(ByVal hWnd As LongLong) As Boolean
    If ProjectStyled = 0 Then Exit Function
    StylesOn = WindowLook(hWnd) <> LOOK_CLASSIC
End Function

' Of uxtheme, for a program's Declare (SysLin.SysLoadLibrary). App: "DarkMode_Explorer" and others that begin so are dark, "" and " " classic,
' 0 is what the program has.
Public Function SetWindowTheme(ByVal hWnd As LongPtr, ByVal App As LongPtr, ByVal Ids As LongPtr) As Long
    Dim s As String, c As Long, k As Long, info(0 To 15) As Long
    If ProjectStyled = 0 Then Exit Function
    If Win32.IsWindow(hWnd) = 0 Then SetWindowTheme = &H80070006: Exit Function        ' E_HANDLE
    If App <> 0 Then
        Do
            c = MemInteger(App + 2 * k)
            If c = 0 Or k = 260 Then Exit Do
            s = s & ChrW$(c)
            k = k + 1
        Loop
        If Trim$(s) = "" Then k = 1 Else k = IIf(LCase$(Left$(s, 8)) = "darkmode", 2, 0)
    End If
    PutTheme hWnd, k
    ' (the list and the text part of a combo box have no window of the program)
    info(0) = 64
    If Win32.GetComboBoxInfo(hWnd, VarPtr(info(0))) <> 0 Then
        PutTheme MemLongLong(VarPtr(info(12))), k
        PutTheme MemLongLong(VarPtr(info(14))), k
    End If
End Function

' The window managers of GTK's desktops give a window with this name on it a dark title bar.
Private Sub DarkTitle(ByVal W As WinData, ByVal Yes As Boolean)
    Dim prop As LongLong, kind As LongLong, s As String
    If ProjectStyled = 0 Then Exit Sub
    s = StrConv("_GTK_THEME_VARIANT" & vbNullChar, vbFromUnicode)
    prop = XLib.XInternAtom(W.Dpy, StrPtr(s), 0)
    s = StrConv("UTF8_STRING" & vbNullChar, vbFromUnicode)
    kind = XLib.XInternAtom(W.Dpy, StrPtr(s), 0)
    s = StrConv("dark" & vbNullChar, vbFromUnicode)
    If Yes Then XLib.XChangeProperty W.Dpy, W.Handle, prop, kind, 8, 0, StrPtr(s), 4 Else XLib.XDeleteProperty W.Dpy, W.Handle, prop
End Sub

Private Sub PutTheme(ByVal hWnd As LongLong, ByVal Which As Long)
    Dim w As WinData
    If hWnd = 0 Then Exit Sub
    If Win32.IsWindow(hWnd) = 0 Then Exit Sub
    If Which = 0 Then Win32.RemovePropW hWnd, StrPtr(THEME) Else Win32.SetPropW hWnd, StrPtr(THEME), Which
    If ProjectStyled <> 0 Then
        Set w = WinOf(hWnd)
        If Not w Is Nothing Then If w.IsTop And w.Dpy <> 0 Then DarkTitle w, Which = 2
    End If
    Win32.SendMessageW hWnd, 794, 0, 0                                                 ' WM_THEMECHANGED
    Win32.SetWindowPos hWnd, 0, 0, 0, 0, 0, &H37                                       ' SWP_FRAMECHANGED, and nothing else
    Win32.InvalidateRect hWnd, 0, 1
End Sub

' The color behind a control: what its parent says when it is asked for the colors of a text box.
Public Function GroundOf(ByVal hWnd As LongLong) As Long
    Dim dc As LongLong
    If ProjectStyled = 0 Then Exit Function
    dc = Win32.GetDC(hWnd)
    Win32.SetBkColor dc, vbWhite
    Win32.SendMessageW Win32.GetAncestor(hWnd, 1), 307, dc, hWnd                       ' WM_CTLCOLOREDIT
    GroundOf = Win32.SetBkColor(dc, vbWhite)
    Win32.ReleaseDC hWnd, dc
End Function

' ---------------------------------------------------------------- colors

Public Function LookColor(ByVal Look As Long, ByVal Which As Long) As Long
    If ProjectStyled = 0 Then Exit Function
    If Look = LOOK_DARK Then
        LookColor = Choose(Which + 1, &H383838, &H686868, &H2A2A2A, &H303030, &H484848, &HF0F0F0, &H808080, &HD77800, &H2B2B2B, &H9A9A9A, _
            &H2B2B2B, &H606060, &H909090, &HB8B8B8, &H585858, &H2D2D2D, &H505050, &H4D4D4D, &H808080)
    Else
        LookColor = Choose(Which + 1, &HFDFDFD, &HC4C4C4, &HECECEC, &HF5F5F5, &HDCDCDC, 0, &HA0A0A0, &HD77800, &HFFFFFF, &H868686, _
            &HF0F0F0, &HC4C4C4, &H8C8C8C, &H606060, &HC0C0C0, &HF0F0F0, &HA0A0A0, &HF2E4D7, &HA0A0A0)
    End If
End Function

' The color between two: Part of 256 is the second one's.
Public Function Between(ByVal A As Long, ByVal B As Long, ByVal Part As Long) As Long
    Dim i As Long, k As Long
    k = 1
    For i = 1 To 3
        Between = Between + ((((A \ k) And 255) * (256 - Part) + ((B \ k) And 255) * Part) \ 256) * k
        k = k * 256
    Next
End Function

' A ground on which the lines of the light theme are too bright.
Public Function IsDark(ByVal Color As Long) As Boolean
    IsDark = (Color And 255) * 3 + (Color \ 256 And 255) * 6 + (Color \ 65536 And 255) < 1000
End Function

' The text of a disabled control on Ground.
Public Function DimText(ByVal Ink As Long, ByVal Ground As Long) As Long
    If ProjectStyled = 0 Then DimText = Win32.GetSysColor(17): Exit Function           ' COLOR_GRAYTEXT
    If IsDark(Ground) Then DimText = Between(Ink, Ground, 128) Else DimText = Win32.GetSysColor(17)
End Function

' A thin line on Ground.
Private Function LineColor(ByVal Ground As Long) As Long
    If IsDark(Ground) Then LineColor = Between(Ground, vbWhite, 60) Else LineColor = Win32.GetSysColor(16)      ' COLOR_BTNSHADOW
End Function

' ---------------------------------------------------------------- drawing

Public Sub LookFill(ByVal Dc As LongLong, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    Dim r(0 To 3) As Long, brush As LongLong
    If ProjectStyled = 0 Then Exit Sub
    If X2 <= X1 Or Y2 <= Y1 Then Exit Sub
    r(0) = X1: r(1) = Y1: r(2) = X2: r(3) = Y2
    brush = Win32.CreateSolidBrush(Color)
    Win32.FillRect Dc, VarPtr(r(0)), brush
    Win32.DeleteObject brush
End Sub

' A line of one pixel along the inside of R.
Public Sub LookFrame(ByVal Dc As LongLong, R() As Long, ByVal Color As Long)
    If ProjectStyled = 0 Then Exit Sub
    LookFill Dc, R(0), R(1), R(2), R(1) + 1, Color
    LookFill Dc, R(0), R(3) - 1, R(2), R(3), Color
    LookFill Dc, R(0), R(1), R(0) + 1, R(3), Color
    LookFill Dc, R(2) - 1, R(1), R(2), R(3), Color
End Sub

' A rectangle with round corners, Radius in quarter pixels, filled and with a line of one pixel. What is outside the corners stays, their edge is
' mixed with it.
Private Sub Rounded(ByVal Dc As LongLong, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Radius As Long, ByVal Face As Long, _
        ByVal Edge As Long)
    Dim n As Long, i As Long, j As Long, a As Long, b As Long, u As Long, v As Long, d As Long, outer As Long, inner As Long, k As Long, x As Long, y As Long, c As Long
    n = (Radius + 3) \ 4
    If 2 * n > X2 - X1 Then n = (X2 - X1) \ 2: Radius = 4 * n
    If 2 * n > Y2 - Y1 Then n = (Y2 - Y1) \ 2: Radius = 4 * n
    ' the straight parts
    LookFill Dc, X1 + n, Y1, X2 - n, Y1 + 1, Edge
    LookFill Dc, X1 + n, Y2 - 1, X2 - n, Y2, Edge
    LookFill Dc, X1, Y1 + n, X1 + 1, Y2 - n, Edge
    LookFill Dc, X2 - 1, Y1 + n, X2, Y2 - n, Edge
    LookFill Dc, X1 + n, Y1 + 1, X2 - n, Y2 - 1, Face
    LookFill Dc, X1 + 1, Y1 + n, X1 + n, Y2 - n, Face
    LookFill Dc, X2 - n, Y1 + n, X2 - 1, Y2 - n, Face
    ' the corners: sixteen points in each pixel
    For j = 0 To n - 1
        For i = 0 To n - 1
            outer = 0: inner = 0
            For b = 0 To 3
                For a = 0 To 3
                    u = 2 * Radius - (8 * i + 2 * a + 1): v = 2 * Radius - (8 * j + 2 * b + 1)
                    d = u * u + v * v
                    If d <= 4 * Radius * Radius Then outer = outer + 1
                    If d <= (2 * Radius - 8) * (2 * Radius - 8) Then inner = inner + 1
                Next
            Next
            If outer > 0 Then
                For k = 0 To 3
                    x = IIf(k And 1, X2 - 1 - i, X1 + i): y = IIf(k And 2, Y2 - 1 - j, Y1 + j)
                    c = Between(Edge, Face, inner * 256 \ outer)
                    If outer < 16 Then c = Between(Win32.GetPixel(Dc, x, y), c, outer * 16)
                    LookFill Dc, x, y, x + 1, y + 1, c
                Next
            End If
        Next
    Next
End Sub

' The parts of "Button" with Windows' numbers: 1 a push button (State 1 to 5: normal, hot, pressed, disabled, default), 2 an option button and
' 3 a check box (the same without the last; 4 more: checked, 8 more: gray), in the rectangle at Place.
Public Sub DrawStyled(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal Kind As String, ByVal Part As Long, ByVal State As Long, ByVal Place As LongLong)
    Dim look As Long, x1 As Long, y1 As Long, x2 As Long, y2 As Long, face As Long, edge As Long, on1 As Long, ink As Long, n As Long, t As Long, k As Long, a As Long, y As Long
    If ProjectStyled = 0 Then Exit Sub
    look = WindowLook(hWnd)
    If look = LOOK_CLASSIC Then look = LOOK_LIGHT
    x1 = MemLong(Place): y1 = MemLong(Place + 4): x2 = MemLong(Place + 8): y2 = MemLong(Place + 12)
    If Part = 1 Then
        face = LookColor(look, Choose(State, LC_FACE, LC_FACE, LC_DOWN, LC_OFF, LC_FACE))
        edge = LookColor(look, Choose(State, LC_LINE, LC_ACCENT, LC_LINE, LC_OFFLINE, LC_ACCENT))
        Rounded Dc, x1, y1, x2, y2, 12 * Dots(Dc) \ 96, face, edge
        Exit Sub
    End If
    If Part <> 2 And Part <> 3 Then Exit Sub
    on1 = (State - 1) \ 4: State = (State - 1) Mod 4 + 1
    n = x2 - x1: If y2 - y1 < n Then n = y2 - y1
    x1 = x1 + (x2 - x1 - n) \ 2: y1 = y1 + (y2 - y1 - n) \ 2
    If on1 = 0 Then
        face = LookColor(look, IIf(State = 3, LC_DOWN, IIf(State = 4, LC_OFF, LC_BOX)))
        edge = LookColor(look, IIf(State = 4, LC_OFFLINE, LC_BOXLINE))
    Else
        face = LookColor(look, IIf(State = 4, LC_OFFTEXT, LC_ACCENT))
        If State = 3 Then face = Between(face, 0, 48)
        edge = face
    End If
    Rounded Dc, x1, y1, x1 + n, y1 + n, IIf(Part = 2, 2 * n, (n * 10) \ 13), face, edge
    If on1 = 0 Then Exit Sub
    ink = IIf(State = 4, LookColor(look, LC_OFF), vbWhite)
    If Part = 2 Then
        k = (n + 1) \ 3
        If ((n - k) And 1) <> 0 Then k = k + 1
        a = (n - k) \ 2
        Rounded Dc, x1 + a, y1 + a, x1 + a + k, y1 + a + k, 2 * k, ink, ink
    ElseIf on1 = 2 Then
        t = (n * 2 + 6) \ 13
        LookFill Dc, x1 + n \ 4, y1 + (n - t) \ 2, x1 + n - n \ 4, y1 + (n - t) \ 2 + t, ink
    Else
        ' the mark: down, then up twice as far
        t = (n * 2 + 6) \ 13: a = (n * 2 + 6) \ 13: k = 2 * a + (n \ 13)
        y = y1 + (n + 1) \ 2 - (t \ 2)
        x2 = x1 + (n - a - k) \ 2
        For face = 0 To a + k
            LookFill Dc, x2 + face, y, x2 + face + 1, y + t, ink
            If face < a Then y = y + 1 Else y = y - 1
        Next
    End If
End Sub

Private Function Dots(ByVal Dc As LongLong) As Long
    Dots = Win32.GetDeviceCaps(Dc, 88)
End Function

' How wide (and high) the box of a check box or the circle of an option button is.
Public Function StyledMark(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal Part As Long) As Long
    StyledMark = GlyphSide(Dc)
End Function

' The frame of a Frame, without what is behind its caption (the rectangle at Skip). State: 1, or 2 for a disabled one.
Public Sub StyledBox(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal State As Long, ByVal Place As LongLong, ByVal Skip As LongLong, ByVal Ground As Long)
    Dim c As Long, x1 As Long, y1 As Long, x2 As Long, y2 As Long
    If ProjectStyled = 0 Then Exit Sub
    If IsDark(Ground) Then c = LineColor(Ground) Else c = Between(Ground, 0, 34)
    x1 = MemLong(Place): y1 = MemLong(Place + 4): x2 = MemLong(Place + 8): y2 = MemLong(Place + 12)
    If MemLong(Skip + 8) > MemLong(Skip) Then
        LookFill Dc, x1, y1, MemLong(Skip) - 2, y1 + 1, c
        LookFill Dc, MemLong(Skip + 8) + 2, y1, x2, y1 + 1, c
    Else
        LookFill Dc, x1, y1, x2, y1 + 1, c
    End If
    LookFill Dc, x1, y1, x1 + 1, y2, c
    LookFill Dc, x2 - 1, y1, x2, y2, c
    LookFill Dc, x1, y2 - 1, x2, y2, c
End Sub

' The edge of a window with WS_EX_CLIENTEDGE: a thin line, and inside it one of the window's own color.
Public Sub StyledFrame(ByVal hWnd As LongLong, ByVal Ground As Long)
    Dim dc As LongLong, r(0 To 3) As Long
    If ProjectStyled = 0 Then Exit Sub
    dc = Win32.GetWindowDC(hWnd)
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    r(2) = r(2) - r(0): r(3) = r(3) - r(1): r(0) = 0: r(1) = 0
    StyledLines dc, r, Ground, True
    Win32.ReleaseDC hWnd, dc
End Sub

' The same two lines in a drawing.
Public Sub StyledLines(ByVal Dc As LongLong, R() As Long, ByVal Ground As Long, ByVal Both As Boolean)
    Dim q(0 To 3) As Long
    If ProjectStyled = 0 Then Exit Sub
    LookFrame Dc, R, LineColor(Ground)
    If Not Both Then Exit Sub
    q(0) = R(0) + 1: q(1) = R(1) + 1: q(2) = R(2) - 1: q(3) = R(3) - 1
    LookFrame Dc, q, Ground
End Sub

' An arrow of two lines in the middle of R. Way: GLYPH_UP to GLYPH_RIGHT.
Public Sub LookArrow(ByVal Dc As LongLong, R() As Long, ByVal Way As Long, ByVal Color As Long)
    Dim n As Long, k As Long, x As Long, y As Long, t As Long, a As Long
    If ProjectStyled = 0 Then Exit Sub
    n = Win32.GetSystemMetrics(2) \ 4                                                  ' how high it is
    If R(2) - R(0) < 2 * n + 3 Or R(3) - R(1) < 2 * n + 3 Then n = 2
    t = 1 + n \ 6
    x = (R(0) + R(2) - 1) \ 2: y = (R(1) + R(3) - 1) \ 2
    For k = 0 To n - 1
        a = k - n \ 2
        Select Case Way
        Case 0: LookFill Dc, x - k, y + a, x - k + 1, y + a + t + 1, Color: LookFill Dc, x + k, y + a, x + k + 1, y + a + t + 1, Color
        Case 1: LookFill Dc, x - k, y - a - t, x - k + 1, y - a + 1, Color: LookFill Dc, x + k, y - a - t, x + k + 1, y - a + 1, Color
        Case 2: LookFill Dc, x + a, y - k, x + a + t + 1, y - k + 1, Color: LookFill Dc, x + a, y + k, x + a + t + 1, y + k + 1, Color
        Case 3: LookFill Dc, x - a - t, y - k, x - a + 1, y - k + 1, Color: LookFill Dc, x - a - t, y + k, x - a + 1, y + k + 1, Color
        End Select
    Next
End Sub

' A window of a dialog in the IDE's dark theme (PagesDark.bas). Kind: 0 the dialog, 1 a control, 2 a box for text.
Public Sub DarkWindow(ByVal hWnd As LongLong, ByVal Kind As Long)
    Dim s As String, rc As Long
    s = "DarkMode_Explorer"
    If hWnd <> 0 Then rc = SetWindowTheme(hWnd, StrPtr(s), 0)
End Sub

' (only Windows has such a setting of the process)
Public Sub DarkProcess(ByVal Yes As Boolean)
End Sub
