Attribute VB_Name = "Frames"
' The part of a window outside its client area: borders, edges and the window's own scroll bars. (Captions are not made here.)
Option Explicit

Private Const WS_BORDER As Long = &H800000
Private Const WS_DLGFRAME As Long = &H400000
Private Const WS_VSCROLL As Long = &H200000
Private Const WS_HSCROLL As Long = &H100000
Private Const WS_THICKFRAME As Long = &H40000
Private Const EX_DLGMODALFRAME As Long = 1
Private Const EX_CLIENTEDGE As Long = &H200
Private Const EX_LEFTSCROLLBAR As Long = &H4000
Private Const EX_STATICEDGE As Long = &H20000
Private Const HTCLIENT As Long = 1
Private Const HTGROWBOX As Long = 4
Private Const HTHSCROLL As Long = 6
Private Const HTVSCROLL As Long = 7
Private Const HTBOTTOMRIGHT As Long = 17
Private Const HTBORDER As Long = 18
Private Const BARS As String = "UBE.Bars"          ' the property of a window with the address of its FrameBars

Private Function StyleOf(ByVal hWnd As LongPtr) As LongLong
    StyleOf = Win32.GetWindowLongPtrW(hWnd, -16)
End Function

Private Function ExStyleOf(ByVal hWnd As LongPtr) As LongLong
    ExStyleOf = Win32.GetWindowLongPtrW(hWnd, -20)
End Function

' It has WS_EX_WINDOWEDGE, which Windows gives by the other styles.
Private Function IsRaised(ByVal Style As LongLong, ByVal ExStyle As LongLong) As Boolean
    If ExStyle And EX_DLGMODALFRAME Then
        IsRaised = True
    ElseIf (ExStyle And EX_STATICEDGE) = 0 Then
        IsRaised = (Style And (WS_THICKFRAME Or WS_DLGFRAME)) <> 0
    End If
End Function

' The frame of a window that can be sized, between its raised edge and what is inside.
Private Function SizerOf(ByVal Style As LongLong) As Long
    If Style And WS_THICKFRAME Then SizerOf = Win32.GetSystemMetrics(32) + Win32.GetSystemMetrics(92) - 3 ' SM_CXFRAME, SM_CXPADDEDBORDER
End Function

' How thick everything around the scroll bars and the client area is.
Private Function RingsOf(ByVal Style As LongLong, ByVal ExStyle As LongLong) As Long
    Dim n As Long
    If IsRaised(Style, ExStyle) Then n = 2 Else If ExStyle And EX_STATICEDGE Then n = 1
    n = n + SizerOf(Style)
    If HasLine(Style, ExStyle) Then n = n + 1
    If ExStyle And EX_CLIENTEDGE Then n = n + 2
    RingsOf = n
End Function

Private Function HasLine(ByVal Style As LongLong, ByVal ExStyle As LongLong) As Boolean
    HasLine = (Style And (WS_BORDER Or WS_DLGFRAME)) <> 0 Or (ExStyle And EX_DLGMODALFRAME) <> 0
End Function

' How many pixels at the left, top, right and bottom of a window are not its client area.
Public Sub FrameInsets(ByVal hWnd As LongPtr, ByVal Style As LongLong, ByVal ExStyle As LongLong, R() As Long)
    Dim n As Long, i As Long
    n = RingsOf(Style, ExStyle)
    For i = 0 To 3: R(i) = n: Next
    If Style And WS_VSCROLL Then
        i = IIf(ExStyle And EX_LEFTSCROLLBAR, 0, 2)
        R(i) = R(i) + Win32.GetSystemMetrics(2)                                      ' SM_CXVSCROLL
    End If
    If Style And WS_HSCROLL Then R(3) = R(3) + Win32.GetSystemMetrics(3)             ' SM_CYHSCROLL
End Sub

' The window without its rings, counted from its corner.
Private Sub InnerPart(ByVal hWnd As LongPtr, ByVal Rings As Long, R() As Long)
    Win32.GetWindowRect hWnd, VarPtr(R(0))
    R(2) = R(2) - R(0): R(3) = R(3) - R(1): R(0) = 0: R(1) = 0
    GlyphShrink R, Rings
End Sub

' Draws all of it; 0, 0 of Dc is the window's corner.
Public Sub FramePaint(ByVal hWnd As LongPtr, ByVal Dc As LongPtr)
    Dim r(0 To 3) As Long, style As LongLong, ex As LongLong, color As Long, d As FrameBars, size As Long, look As Long
    style = StyleOf(hWnd): ex = ExStyleOf(hWnd)
    If ProjectStyled <> 0 Then look = WindowLook(hWnd)
    InnerPart hWnd, 0, r
    If IsRaised(style, ex) Then
        GlyphFrame Dc, r, 22, 21                                                     ' COLOR_3DLIGHT, COLOR_3DDKSHADOW
        GlyphFrame Dc, r, 20, 16                                                     ' COLOR_3DHILIGHT, COLOR_3DSHADOW
    ElseIf ex And EX_STATICEDGE Then
        GlyphFrame Dc, r, 16, 20
    End If
    color = IIf(Win32.GetActiveWindow() = hWnd, 10, 11)                              ' COLOR_ACTIVEBORDER, COLOR_INACTIVEBORDER
    size = SizerOf(style)
    If size > 0 Then GlyphFrame Dc, r, color, color, size
    color = IIf(IsRaised(style, ex) Or (ex And EX_CLIENTEDGE) <> 0, 15, 6)           ' COLOR_3DFACE, COLOR_WINDOWFRAME
    If HasLine(style, ex) Then GlyphFrame Dc, r, color, color
    If (ex And EX_CLIENTEDGE) <> 0 And look <> LOOK_CLASSIC Then
        StyledLines Dc, r, GroundOf(hWnd), True
        GlyphShrink r, 2
    ElseIf ex And EX_CLIENTEDGE Then
        GlyphFrame Dc, r, 16, 20
        GlyphFrame Dc, r, 21, 22
    End If
    If (style And (WS_VSCROLL Or WS_HSCROLL)) = 0 Then Exit Sub
    Set d = BarsOf(hWnd)
    If style And WS_VSCROLL Then BarDraw d.Down, Dc
    If style And WS_HSCROLL Then BarDraw d.Across, Dc
    If (style And WS_VSCROLL) = 0 Or (style And WS_HSCROLL) = 0 Then Exit Sub
    r(0) = d.Down.X1: r(1) = d.Across.Y1: r(2) = d.Down.X2: r(3) = d.Across.Y2       ' the corner between them
    If look <> LOOK_CLASSIC Then LookFill Dc, r(0), r(1), r(2), r(3), LookColor(look, LC_TRACK): Exit Sub
    If style And WS_THICKFRAME Then GlyphGrip Dc, r, (ex And EX_LEFTSCROLLBAR) <> 0 Else GlyphFill Dc, r(0), r(1), r(2), r(3), 15
End Sub

' ---------------------------------------------------------------- the scroll bars

' The scroll bars of a window, each in its place.
Private Function BarsOf(ByVal hWnd As LongPtr) As FrameBars
    Dim d As FrameBars, r(0 To 3) As Long, style As LongLong, ex As LongLong, wide As Long, high As Long, at As LongLong
    at = Win32.GetPropW(hWnd, StrPtr(BARS))
    If at = 0 Then
        Set d = New FrameBars
        Set d.Across = NewBar(hWnd, False)
        Set d.Down = NewBar(hWnd, True)
        Win32.SetPropW hWnd, StrPtr(BARS), ObjPtr(d)
        Set BarsOf = d
    Else
        MemLongLong(VarPtr(d)) = at
        Set BarsOf = d
    End If
    MemLongLong(VarPtr(d)) = 0                     ' (the window holds it)
    style = StyleOf(hWnd): ex = ExStyleOf(hWnd)
    InnerPart hWnd, RingsOf(style, ex), r
    If style And WS_VSCROLL Then wide = Win32.GetSystemMetrics(2)
    If style And WS_HSCROLL Then high = Win32.GetSystemMetrics(3)
    If ex And EX_LEFTSCROLLBAR Then
        Place BarsOf.Down, r(0), r(1), r(0) + wide, r(3) - high
        Place BarsOf.Across, r(0) + wide, r(3) - high, r(2), r(3)
    Else
        Place BarsOf.Down, r(2) - wide, r(1), r(2), r(3) - high
        Place BarsOf.Across, r(0), r(3) - high, r(2) - wide, r(3)
    End If
End Function

Private Function NewBar(ByVal hWnd As LongPtr, ByVal Vertical As Boolean) As ScrollData
    Set NewBar = New ScrollData
    NewBar.Owner = hWnd
    NewBar.InFrame = True
    NewBar.Vertical = Vertical
    NewBar.Most = 100
End Function

Private Sub Place(ByVal D As ScrollData, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    D.X1 = X1: D.Y1 = Y1: D.X2 = X2: D.Y2 = Y2
End Sub

' SetScrollInfo: Bar 0 the horizontal one, 1 the vertical one, 2 a control.
' A bar with nothing to scroll goes away (or is off, with SIF_DISABLENOSCROLL).
Public Function FrameSetInfo(ByVal hWnd As LongPtr, ByVal Bar As Long, ByVal Info As LongPtr, ByVal Redraw As Long) As Long
    Dim b As ScrollData, mask As Long, least As Long, most As Long, page As LongLong, pos As Long, none As Boolean
    If Bar = 2 Then FrameSetInfo = Win32.SendMessageW(hWnd, 233, Redraw, Info): Exit Function
    mask = MemLong(Info + 4)
    If (mask And 1) = 0 And Not HasBars(hWnd) Then Exit Function                     ' (a bar begins with its range)
    Set b = OneBar(hWnd, Bar)
    If mask And 1 Then
        none = MemLong(Info + 12) <= MemLong(Info + 8)
    ElseIf mask And 2 Then
        none = b.Most <= b.Least And b.Page = 0 And MemLong(Info + 16) <> 0
    End If
    If none And IsIdle(hWnd, 1 - Bar) Then
        ' neither bar is of use: all their values begin again
        If (mask And 9) = 0 Then FrameShowBar hWnd, Bar, False
        FrameGone hWnd
        If (mask And 9) = 0 Then Exit Function
        Set b = OneBar(hWnd, Bar)
    End If
    least = b.Least: most = b.Most: page = b.Page: pos = b.Pos
    FrameSetInfo = BarSetInfo(b, Info, False)
    If b.Least = least And b.Most = most And b.Page = page And b.Pos = pos Then Exit Function
    none = CLngLng(b.Most) - b.Least < b.Page Or ((mask And 1) <> 0 And b.Most <= b.Least)
    If (mask And 8) <> 0 And (StyleOf(hWnd) And BitsOf(Bar)) <> 0 Then b.Off = IIf(none, 3, 0)
    If (mask And 3) <> 0 And ((mask And 8) = 0 Or Not none) Then FrameShowBar hWnd, Bar, Not none
    If Redraw <> 0 Then BarRedraw b
End Function

' GetScrollInfo; 0 when the window never had a scroll bar.
Public Function FrameGetInfo(ByVal hWnd As LongPtr, ByVal Bar As Long, ByVal Info As LongPtr) As Long
    If Bar = 2 Then
        FrameGetInfo = Win32.SendMessageW(hWnd, 234, 0, Info)
    ElseIf HasBars(hWnd) Then
        FrameGetInfo = BarGetInfo(OneBar(hWnd, Bar), Info)
    End If
End Function

' The bar has no range and is not shown.
Private Function IsIdle(ByVal hWnd As LongPtr, ByVal Bar As Long) As Boolean
    Dim b As ScrollData
    If StyleOf(hWnd) And BitsOf(Bar) Then Exit Function
    Set b = OneBar(hWnd, Bar)
    IsIdle = b.Most <= b.Least
End Function

Private Function HasBars(ByVal hWnd As LongPtr) As Boolean
    HasBars = Win32.GetPropW(hWnd, StrPtr(BARS)) <> 0 Or (StyleOf(hWnd) And BitsOf(3)) <> 0
End Function

' The style of bar 0, 1 or 3 (both).
Private Function BitsOf(ByVal Bar As Long) As Long
    If Bar <> 1 Then BitsOf = WS_HSCROLL
    If Bar <> 0 Then BitsOf = BitsOf Or WS_VSCROLL
End Function

Private Function OneBar(ByVal hWnd As LongPtr, ByVal Bar As Long) As ScrollData
    If Bar = 1 Then Set OneBar = BarsOf(hWnd).Down Else Set OneBar = BarsOf(hWnd).Across
End Function

' ShowScrollBar: Bar 0, 1, or 3 for both; 2 shows or hides a control.
Public Sub FrameShowBar(ByVal hWnd As LongPtr, ByVal Bar As Long, ByVal Show As Boolean)
    Dim was As LongLong, style As LongLong
    If Bar = 2 Then Win32.ShowWindow hWnd, IIf(Show, 5, 0): Exit Sub
    was = StyleOf(hWnd)
    If Show Then style = was Or BitsOf(Bar) Else style = was And Not CLngLng(BitsOf(Bar))
    If style = was Then Exit Sub
    BarsOf hWnd                                    ' (from now on it has values)
    Win32.SetWindowLongPtrW hWnd, -16, style
    Win32.SetWindowPos hWnd, 0, 0, 0, 0, 0, &H37   ' SWP_FRAMECHANGED, SWP_NOACTIVATE, SWP_NOZORDER, SWP_NOMOVE, SWP_NOSIZE
End Sub

Private Function IsIn(R() As Long, ByVal X As Long, ByVal Y As Long) As Boolean
    IsIn = X >= R(0) And Y >= R(1) And X < R(2) And Y < R(3)
End Function

' What is at a place, counted from the window's corner: the HT codes of WM_NCHITTEST.
Public Function FrameHit(ByVal hWnd As LongPtr, ByVal X As Long, ByVal Y As Long) As Long
    Dim r(0 To 3) As Long, style As LongLong, ex As LongLong, d As FrameBars, down As Boolean, across As Boolean, edge As Long
    style = StyleOf(hWnd): ex = ExStyleOf(hWnd)
    InnerPart hWnd, 0, r
    If Not IsIn(r, X, Y) Then Exit Function        ' HTNOWHERE
    If style And WS_THICKFRAME Then
        edge = RingsOf(style, ex)
        If ex And EX_CLIENTEDGE Then edge = edge - 2
        GlyphShrink r, edge
        If Not IsIn(r, X, Y) Then
            GlyphShrink r, Win32.GetSystemMetrics(31)                                ' SM_CYSIZE: how far the corners go
            ' HTLEFT, HTRIGHT, HTTOP, HTTOPLEFT, HTTOPRIGHT, HTBOTTOM, HTBOTTOMLEFT, HTBOTTOMRIGHT
            FrameHit = 9 + IIf(X < r(0), 1, 0) + IIf(X >= r(2), 2, 0) + IIf(Y < r(1), 3, 0) + IIf(Y >= r(3), 6, 0)
            Exit Function
        End If
    End If
    InnerPart hWnd, RingsOf(style, ex), r
    If Not IsIn(r, X, Y) Then FrameHit = HTBORDER: Exit Function
    FrameHit = HTCLIENT
    If (style And (WS_VSCROLL Or WS_HSCROLL)) = 0 Then Exit Function
    Set d = BarsOf(hWnd)
    down = X >= d.Down.X1 And X < d.Down.X2
    across = Y >= d.Across.Y1
    If down And across And (ex And EX_LEFTSCROLLBAR) = 0 Then
        FrameHit = IIf(style And WS_THICKFRAME, HTBOTTOMRIGHT, HTGROWBOX)
    ElseIf across Then
        FrameHit = HTHSCROLL
    ElseIf down Then
        FrameHit = HTVSCROLL
    End If
End Function

' The mouse on the scroll bars of a window. True: the message was for them.
Public Function FrameMouse(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Boolean
    Dim d As FrameBars, b As ScrollData, r(0 To 3) As Long, p(0 To 1) As Long
    Select Case Msg
    Case 161, 163                                  ' WM_NCLBUTTONDOWN, WM_NCLBUTTONDBLCLK
        If W <> HTHSCROLL And W <> HTVSCROLL Then Exit Function
    Case 512, 514, 533, 275                        ' WM_MOUSEMOVE, WM_LBUTTONUP, WM_CAPTURECHANGED, WM_TIMER
        If Win32.GetPropW(hWnd, StrPtr(BARS)) = 0 Then Exit Function
    Case Else
        Exit Function
    End Select
    Set d = BarsOf(hWnd)
    p(0) = MemInteger(VarPtr(L)): p(1) = MemInteger(VarPtr(L) + 2)
    Win32.GetWindowRect hWnd, VarPtr(r(0))
    If Msg = 161 Or Msg = 163 Then
        If W = HTVSCROLL Then Set d.Held = d.Down Else Set d.Held = d.Across
    End If
    Set b = d.Held                                 ' (stays here when the window lets go of it meanwhile)
    If b Is Nothing Then Exit Function
    FrameMouse = True
    Select Case Msg
    Case 161, 163
        BarDown b, p(0) - r(0), p(1) - r(1)
        If b.Part <> 0 Then Follow hWnd, b
    Case 512
        Win32.ClientToScreen hWnd, VarPtr(p(0))
        BarMove b, p(0) - r(0), p(1) - r(1)
    Case 514: BarUp b
    Case 533: If L <> hWnd Then BarStop b
    Case 275: FrameMouse = BarTick(b, W)
    End Select
    If b.Part = 0 Then Set d.Held = Nothing
End Function

' The mouse holds a scroll bar of the window until its button is let go. As in Windows the window itself hears nothing of the mouse and the
' keys meanwhile; everything else goes on.
Private Sub Follow(ByVal hWnd As LongPtr, ByVal B As ScrollData)
    Dim m(0 To 5) As LongLong, n As Long
    Do While B.Part <> 0 And Win32.GetCapture() = hWnd
        n = 0
        If Win32.PeekMessageW(VarPtr(m(0)), 0, 0, 0, 1) <> 0 Then n = MemLong(VarPtr(m(1)))
        If n = 18 Then Win32.PostMessageW hWnd, 18, m(2), 0: Exit Do                 ' WM_QUIT stays for the program's own loop
        Select Case n
        Case 0: Win32.WaitMessage                  ' (none; it does not wait when the mouse was just taken away)
        Case 512, 514: FrameMouse hWnd, n, m(2), m(3)
        Case 513 To 521
        Case 256: If m(2) = 27 Then Exit Do        ' Esc
        Case 257 To 265
        Case 275                                   ' WM_TIMER: the bar's own, or another
            If m(0) <> hWnd Then
                Win32.DispatchMessageW VarPtr(m(0))
            ElseIf Not FrameMouse(hWnd, n, m(2), m(3)) Then
                Win32.DispatchMessageW VarPtr(m(0))
            End If
        Case Else: Win32.DispatchMessageW VarPtr(m(0))
        End Select
    Loop
    If B.Part = 0 Then Exit Sub
    BarStop B
    If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
End Sub

' The window is destroyed (WM_NCDESTROY).
Public Sub FrameGone(ByVal hWnd As LongPtr)
    Dim d As FrameBars
    MemLongLong(VarPtr(d)) = Win32.GetPropW(hWnd, StrPtr(BARS))                      ' (let go at the end of this procedure)
    Win32.RemovePropW hWnd, StrPtr(BARS)
End Sub
