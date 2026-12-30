Attribute VB_Name = "ScrollBars"
' Windows' SCROLLBAR class with the classic look. The bars at the edges of windows (Frames.bas) use the same procedures.
Option Explicit

Private Const PART_THUMB As Long = 3
Private Const TIMER_REPEAT As Long = &HFFFE   ' while an arrow or the way beside the thumb is held
Private Const TIMER_BLINK As Long = &HFFFF

' The object of a window; Nothing before it is made and after it is gone.
Private Function DataOf(ByVal hWnd As LongPtr) As ScrollData
    Dim d As ScrollData
    MemLongLong(VarPtr(d)) = Win32.GetWindowLongPtrW(hWnd, 0)
    Set DataOf = d
    MemLongLong(VarPtr(d)) = 0
End Function

Private Sub Create(ByVal hWnd As LongPtr)
    Dim d As ScrollData
    Set d = New ScrollData
    d.Owner = hWnd
    d.Vertical = (Win32.GetWindowLongPtrW(hWnd, -16) And 1) <> 0                     ' SBS_VERT
    Win32.SetWindowLongPtrW hWnd, 0, ObjPtr(d)
    MemLongLong(VarPtr(d)) = 0                     ' (the window holds it now)
End Sub

Public Function ScrollProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim d As ScrollData, gone As ScrollData, paint(0 To 8) As LongLong, dc As LongLong, r(0 To 3) As Long, code As Long
    Set d = DataOf(hWnd)
    If d Is Nothing Then
        If Msg = 129 Then Create hWnd              ' WM_NCCREATE
        ScrollProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Exit Function
    End If
    Win32.GetClientRect hWnd, VarPtr(r(0))
    d.X2 = r(2): d.Y2 = r(3)
    Select Case Msg
    Case 15                                        ' WM_PAINT
        dc = Win32.BeginPaint(hWnd, VarPtr(paint(0)))
        BarDraw d, dc
        If d.Blink Then BarFlip d, dc
        Win32.EndPaint hWnd, VarPtr(paint(0))
    Case 792: BarDraw d, W                         ' WM_PRINTCLIENT
    Case 20: ScrollProc = 1                        ' WM_ERASEBKGND
    Case 10                                        ' WM_ENABLE
        d.Off = IIf(W = 0, 3, 0)
        BarRedraw d
    Case 7                                         ' WM_SETFOCUS
        BarFocus d
    Case 8                                         ' WM_KILLFOCUS
        Win32.KillTimer hWnd, TIMER_BLINK
        BarBlink d, False
    Case 135: ScrollProc = 1                       ' WM_GETDLGCODE: DLGC_WANTARROWS
    Case 256                                       ' WM_KEYDOWN
        code = CodeOf(W)
        If code >= 0 Then Tell d, code, 0
    Case 257: If CodeOf(W) >= 0 Then Tell d, 8, 0  ' WM_KEYUP: SB_ENDSCROLL
    Case 513, 515                                  ' WM_LBUTTONDOWN, WM_LBUTTONDBLCLK
        If Win32.GetWindowLongPtrW(hWnd, -16) And &H10000 Then Win32.SetFocus hWnd   ' WS_TABSTOP
        BarDown d, MemInteger(VarPtr(L)), MemInteger(VarPtr(L) + 2)
    Case 512: BarMove d, MemInteger(VarPtr(L)), MemInteger(VarPtr(L) + 2)            ' WM_MOUSEMOVE
    Case 514: BarUp d                              ' WM_LBUTTONUP
    Case 533: If L <> hWnd Then BarStop d          ' WM_CAPTURECHANGED
    Case 275: BarTick d, W                         ' WM_TIMER
    Case 224                                       ' SBM_SETPOS
        ScrollProc = d.Pos
        BarSetValues d, d.Least, d.Most, d.Page, W, L <> 0
    Case 225: ScrollProc = d.Pos                   ' SBM_GETPOS
    Case 226, 230                                  ' SBM_SETRANGE, SBM_SETRANGEREDRAW
        ScrollProc = d.Pos
        BarSetValues d, W, L, d.Page, d.Pos, Msg = 230
    Case 227                                       ' SBM_GETRANGE
        If W <> 0 Then MemLong(W) = d.Least
        If L <> 0 Then MemLong(L) = d.Most
    Case 228                                       ' SBM_ENABLE_ARROWS
        code = d.Off
        If W = 0 Then d.Off = 0 Else d.Off = code Or (W And 3)
        If d.Off <> code Then BarRedraw d: ScrollProc = 1
    Case 233: ScrollProc = BarSetInfo(d, L, W <> 0)                                  ' SBM_SETSCROLLINFO
    Case 234: ScrollProc = BarGetInfo(d, L)        ' SBM_GETSCROLLINFO
    Case Else
        ScrollProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        If Msg = 130 Then                          ' WM_NCDESTROY
            Win32.SetWindowLongPtrW hWnd, 0, 0
            MemLongLong(VarPtr(gone)) = ObjPtr(d)  ' (let go at the end of this procedure)
        End If
    End Select
End Function

' The SB_ code of a key, -1: it is none for a scroll bar.
Private Function CodeOf(ByVal Key As Long) As Long
    Select Case Key
    Case 33: CodeOf = 2                            ' Page Up: SB_PAGEUP
    Case 34: CodeOf = 3
    Case 35: CodeOf = 7                            ' End: SB_BOTTOM
    Case 36: CodeOf = 6
    Case 37, 38: CodeOf = 0                        ' Left, Up: SB_LINEUP
    Case 39, 40: CodeOf = 1
    Case Else: CodeOf = -1
    End Select
End Function

' WM_HSCROLL, WM_VSCROLL
Private Sub Tell(ByVal D As ScrollData, ByVal Code As Long, ByVal Pos As Long)
    Dim target As LongLong, bar As LongLong
    target = D.Owner
    If Not D.InFrame Then bar = target: target = Win32.GetAncestor(target, 1)
    Win32.SendMessageW target, IIf(D.Vertical, 277, 276), LowPart(Code Or (Pos And 65535) * 65536^), bar
End Sub

' ---------------------------------------------------------------- its numbers

' SCROLLINFO at Info goes into the bar; the answer is its position.
Public Function BarSetInfo(ByVal D As ScrollData, ByVal Info As LongPtr, ByVal Redraw As Boolean) As Long
    Dim mask As Long, least As Long, most As Long, page As LongLong, pos As Long, off As Long
    mask = MemLong(Info + 4)
    least = D.Least: most = D.Most: page = D.Page: pos = D.Pos
    If mask And 1 Then least = MemLong(Info + 8): most = MemLong(Info + 12)
    If mask And 2 Then page = MemLong(Info + 16) And &HFFFFFFFF^
    If mask And 4 Then pos = MemLong(Info + 20)
    ' SIF_DISABLENOSCROLL: a bar with nothing to scroll is off
    If mask And 8 Then
        If mask And 3 Then If CLngLng(most) - least < page Then off = 3
        If mask And 1 Then If most <= least Then off = 3
    End If
    BarSetValues D, least, most, page, pos, Redraw, off
    BarSetInfo = D.Pos
End Function

Public Sub BarSetValues(ByVal D As ScrollData, ByVal Least As Long, ByVal Most As Long, ByVal Page As LongLong, ByVal Pos As LongLong, _
    ByVal Redraw As Boolean, Optional ByVal Off As Long)
    Dim last As LongLong
    If Most < Least Then Most = Least
    If Page > CLngLng(Most) - Least + 1 Then Page = CLngLng(Most) - Least + 1
    last = Most
    If Page > 1 Then last = last - Page + 1
    If Pos > last Then Pos = last
    If Pos < Least Then Pos = Least
    D.Least = Least: D.Most = Most: D.Page = Page: D.Pos = Pos
    If Not Redraw Then Exit Sub
    D.Off = Off
    BarRedraw D
End Sub

' Fills SCROLLINFO at Info.
Public Function BarGetInfo(ByVal D As ScrollData, ByVal Info As LongPtr) As Long
    Dim mask As Long
    mask = MemLong(Info + 4)
    If mask And 1 Then MemLong(Info + 8) = D.Least: MemLong(Info + 12) = D.Most
    If mask And 2 Then MemLong(Info + 16) = LowPart(D.Page)
    If mask And 4 Then MemLong(Info + 20) = D.Pos
    If mask And 16 Then MemLong(Info + 24) = IIf(D.Part = PART_THUMB, D.TrackPos, D.Pos)
    BarGetInfo = 1
End Function

Private Function LowPart(ByVal V As LongLong) As Long
    LowPart = MemLong(VarPtr(V))
End Function

' ---------------------------------------------------------------- its picture

' Where its parts are; the thumb that the mouse moves stays where that has put it.
Private Sub BarLay(ByVal D As ScrollData)
    Dim size As Long, room As Long
    size = LengthOf(D)
    D.Arrow = Win32.GetSystemMetrics(IIf(D.Vertical, 20, 21))                        ' SM_CYVSCROLL, SM_CXHSCROLL
    If size < 2 * D.Arrow Then D.Arrow = size \ 2
    room = size - 2 * D.Arrow
    size = Win32.GetSystemMetrics(IIf(D.Vertical, 9, 10))                            ' SM_CYVTHUMB, SM_CXHTHUMB
    If D.Page > 0 Then size = Greater(size \ 2, Scaled(room, D.Page, CLngLng(D.Most) - D.Least + 1))
    If size > room Or (D.Off And 3) = 3 Then size = 0
    D.ThumbSize = size
    If D.Part <> PART_THUMB Then D.Thumb = D.Arrow + Scaled(room - size, CLngLng(D.Pos) - D.Least, Span(D))
End Sub

Private Function LengthOf(ByVal D As ScrollData) As Long
    If D.Vertical Then LengthOf = D.Y2 - D.Y1 Else LengthOf = D.X2 - D.X1
End Function

' How far the position can go.
Private Function Span(ByVal D As ScrollData) As LongLong
    Span = CLngLng(D.Most) - D.Least
    If D.Page > 1 Then Span = Span - D.Page + 1
End Function

' A * B / C, rounded; -1 when C is 0: a thumb that cannot move stands one pixel off, as Windows has it.
Private Function Scaled(ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As LongLong
    If C = 0 Then Scaled = -1 Else Scaled = (A * B + C \ 2) \ C
End Function

Private Function Greater(ByVal A As LongLong, ByVal B As LongLong) As LongLong
    If A > B Then Greater = A Else Greater = B
End Function

' The place from First to Last along the bar.
Private Sub Piece(ByVal D As ScrollData, R() As Long, ByVal First As Long, ByVal Last As Long)
    If D.Vertical Then
        R(0) = D.X1: R(2) = D.X2: R(1) = D.Y1 + First: R(3) = D.Y1 + Last
    Else
        R(1) = D.Y1: R(3) = D.Y2: R(0) = D.X1 + First: R(2) = D.X1 + Last
    End If
End Sub

Public Sub BarDraw(ByVal D As ScrollData, ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, size As Long
    BarLay D
    size = LengthOf(D)
    If ProjectStyled <> 0 Then If WindowLook(D.Owner) <> LOOK_CLASSIC Then DrawFlat D, Dc, WindowLook(D.Owner), size: Exit Sub
    Piece D, r, 0, D.Arrow
    GlyphScroll Dc, r, ArrowLook(D, 1)
    Piece D, r, size - D.Arrow, size
    GlyphScroll Dc, r, ArrowLook(D, 5)
    If D.ThumbSize = 0 Then
        DrawWay D, Dc, D.Arrow, size - D.Arrow, 0
    Else
        DrawWay D, Dc, D.Arrow, D.Thumb, 2
        DrawWay D, Dc, D.Thumb + D.ThumbSize, size - D.Arrow, 4
        Piece D, r, D.Thumb, D.Thumb + D.ThumbSize
        GlyphThumb Dc, r
        GlyphFill Dc, r(0), r(1), r(2), r(3), 15
    End If
End Sub

' With today's look: two arrows and a bar on a plain ground.
Private Sub DrawFlat(ByVal D As ScrollData, ByVal Dc As LongLong, ByVal Look As Long, ByVal Size As Long)
    Dim r(0 To 3) As Long, k As Long, a As Long, held As Boolean
    LookFill Dc, D.X1, D.Y1, D.X2, D.Y2, LookColor(Look, LC_TRACK)
    For k = 0 To 1
        If k = 0 Then Piece D, r, 0, D.Arrow Else Piece D, r, Size - D.Arrow, Size
        held = D.Part = IIf(k = 0, 1, 5) And D.Inside
        If held Then LookFill Dc, r(0), r(1), r(2), r(3), LookColor(Look, LC_HELD)
        LookArrow Dc, r, IIf(D.Vertical, GLYPH_UP, GLYPH_LEFT) + k, LookColor(Look, IIf((D.Off And (k + 1)) <> 0, LC_OFFARROW, LC_ARROW))
    Next
    If D.ThumbSize = 0 Then Exit Sub
    Piece D, r, D.Thumb, D.Thumb + D.ThumbSize
    a = Win32.GetSystemMetrics(2) \ 8
    If D.Vertical Then r(0) = r(0) + a: r(2) = r(2) - a Else r(1) = r(1) + a: r(3) = r(3) - a
    LookFill Dc, r(0), r(1), r(2), r(3), LookColor(Look, IIf(D.Part = PART_THUMB, LC_HELD, LC_THUMB))
End Sub

' How the arrow of a part is drawn.
Private Function ArrowLook(ByVal D As ScrollData, ByVal Part As Long) As Long
    Dim look As Long
    look = IIf(D.Vertical, GLYPH_UP, GLYPH_LEFT) + Part \ 5
    If D.Off And (Part \ 5 + 1) Then look = look Or GLYPH_OFF
    If D.Part = Part Then If D.Inside Then look = look Or GLYPH_PUSHED Or GLYPH_FLAT
    ArrowLook = look
End Function

' The ground before or after the thumb; dark where the mouse holds it.
Private Sub DrawWay(ByVal D As ScrollData, ByVal Dc As LongLong, ByVal First As Long, ByVal Last As Long, ByVal Part As Long)
    Dim r(0 To 3) As Long, brush As LongLong
    If Last <= First Then Exit Sub
    Piece D, r, First, Last
    ' WM_CTLCOLORSCROLLBAR: the parent chooses the brush
    If Not D.InFrame Then brush = Win32.SendMessageW(Win32.GetAncestor(D.Owner, 1), &H137, Dc, D.Owner)
    If brush = 0 Or brush = Win32.GetSysColorBrush(0) Then GlyphDither Dc, r, True Else Win32.FillRect Dc, VarPtr(r(0)), brush
    If Part <> 0 Then If D.Part = Part Then If D.Inside Then Win32.BitBlt Dc, r(0), r(1), r(2) - r(0), r(3) - r(1), 0, 0, 0, &H550009 ' DSTINVERT
End Sub

' Draws it at once.
Public Sub BarRedraw(ByVal D As ScrollData)
    Dim dc As LongLong
    If Win32.IsWindowVisible(D.Owner) = 0 Then Exit Sub
    dc = BarDc(D)
    BarDraw D, dc
    If D.Blink Then BarFlip D, dc
    Win32.ReleaseDC D.Owner, dc
End Sub

Private Function BarDc(ByVal D As ScrollData) As LongLong
    If D.InFrame Then BarDc = Win32.GetWindowDC(D.Owner) Else BarDc = Win32.GetDC(D.Owner)
End Function

' The other half of the thumb's blinking.
Private Sub BarFlip(ByVal D As ScrollData, ByVal Dc As LongLong)
    Dim r(0 To 3) As Long
    BarLay D
    If D.ThumbSize = 0 Then Exit Sub
    Piece D, r, D.Thumb, D.Thumb + D.ThumbSize
    GlyphShrink r, 2
    GlyphFlip Dc, r
End Sub

' ---------------------------------------------------------------- the mouse

' The part at a place, 0: none.
Private Function PartAt(ByVal D As ScrollData, ByVal X As Long, ByVal Y As Long) As Long
    Dim at As Long
    BarLay D
    If X < D.X1 Or Y < D.Y1 Or X >= D.X2 Or Y >= D.Y2 Then Exit Function
    If D.Vertical Then at = Y - D.Y1 Else at = X - D.X1
    If at < D.Arrow Then
        PartAt = 1
    ElseIf at >= LengthOf(D) - D.Arrow Then
        PartAt = 5
    ElseIf D.ThumbSize = 0 Then
        Exit Function
    ElseIf at < D.Thumb Then
        PartAt = 2
    ElseIf at < D.Thumb + D.ThumbSize Then
        PartAt = PART_THUMB
    Else
        PartAt = 4
    End If
End Function

Public Sub BarDown(ByVal D As ScrollData, ByVal X As Long, ByVal Y As Long)
    Dim part As Long
    part = PartAt(D, X, Y)
    If part = 0 Then Exit Sub
    If part = 1 Then If D.Off And 1 Then Exit Sub
    If part = 5 Then If D.Off And 2 Then Exit Sub
    If part = PART_THUMB Then If Span(D) = 0 Or LengthOf(D) - 2 * D.Arrow = D.ThumbSize Then Exit Sub          ' it cannot move
    BarBlink D, False
    D.MouseX = X: D.MouseY = Y
    D.Part = part
    Win32.SetCapture D.Owner
    If part = PART_THUMB Then
        D.Grab = IIf(D.Vertical, Y - D.Y1, X - D.X1) - D.Thumb
        D.TrackPos = D.Pos
        D.StartAt = D.Thumb
        Tell D, 5, D.Pos                                                             ' SB_THUMBTRACK
    Else
        Win32.SetTimer D.Owner, TIMER_REPEAT, 400, 0
        Scroll D, True
    End If
End Sub

' The mouse came over the held part, or it still is there when the timer runs.
Private Sub Scroll(ByVal D As ScrollData, ByVal Fresh As Boolean)
    D.Inside = True
    If Fresh Then BarRedraw D
    Tell D, Choose(D.Part, 0, 2, 0, 3, 1), 0
End Sub

Public Sub BarMove(ByVal D As ScrollData, ByVal X As Long, ByVal Y As Long)
    Dim part As Long
    If D.Part = 0 Then Exit Sub
    D.MouseX = X: D.MouseY = Y
    If D.Part = PART_THUMB Then
        If D.Vertical Then MoveThumb D, Y - D.Y1, X - D.X1, D.X2 - D.X1 Else MoveThumb D, X - D.X1, Y - D.Y1, D.Y2 - D.Y1
        Exit Sub
    End If
    part = PartAt(D, X, Y)
    If (part = D.Part) = D.Inside Then Exit Sub
    If D.Inside Then
        D.Inside = False
        BarRedraw D
    Else
        Win32.SetTimer D.Owner, TIMER_REPEAT, 50, 0
        Scroll D, True
    End If
End Sub

' The thumb goes with the mouse; far from the bar it jumps back to where it was. Along, Across: the mouse; Thick: the bar.
Private Sub MoveThumb(ByVal D As ScrollData, ByVal Along As Long, ByVal Across As Long, ByVal Thick As Long)
    Dim at As Long, room As Long, pos As Long, far As Long
    BarLay D
    room = LengthOf(D) - 2 * D.Arrow - D.ThumbSize
    far = 2 * Win32.GetSystemMetrics(IIf(D.Vertical, 9, 10))
    If Across < -8 * Thick Or Across >= 9 * Thick Or Along < -far Or Along >= LengthOf(D) + far Then
        at = D.StartAt
    Else
        at = Along - D.Grab - D.Arrow
        If at < 0 Then at = 0
        If at > room Then at = room
        at = at + D.Arrow
    End If
    If at = D.Thumb Then Exit Sub
    pos = D.Least + Scaled(at - D.Arrow, Span(D), room)
    If pos <> D.TrackPos Then
        D.TrackPos = pos
        Tell D, 5, pos
    End If
    D.Thumb = at
    BarRedraw D
End Sub

Public Sub BarUp(ByVal D As ScrollData)
    Dim part As Long
    part = D.Part
    If part = 0 Then Exit Sub
    If part = PART_THUMB Then Tell D, 4, D.TrackPos                                  ' SB_THUMBPOSITION
    BarStop D
    Win32.ReleaseCapture
    Tell D, 8, 0                                                                     ' SB_ENDSCROLL
End Sub

' The mouse holds it no more.
Public Sub BarStop(ByVal D As ScrollData)
    If D.Part = 0 Then Exit Sub
    D.Part = 0: D.Inside = False
    Win32.KillTimer D.Owner, TIMER_REPEAT
    BarRedraw D
    If Not D.InFrame Then If Win32.GetFocus() = D.Owner Then BarFocus D
End Sub

' A timer of the bar. False: it is none of its own.
Public Function BarTick(ByVal D As ScrollData, ByVal Timer As LongPtr) As Boolean
    BarTick = (Timer = TIMER_BLINK Or Timer = TIMER_REPEAT)
    If Timer = TIMER_BLINK Then
        If D.Part = 0 Then BarBlink D, Not D.Blink
    ElseIf Timer = TIMER_REPEAT And D.Part <> 0 Then
        Win32.SetTimer D.Owner, TIMER_REPEAT, 50, 0
        If D.Inside Then BarMove D, D.MouseX, D.MouseY                               ' (the thumb may have come under it)
        If D.Inside Then Scroll D, False
    End If
End Function

' The thumb blinks from now on, first dark.
Private Sub BarFocus(ByVal D As ScrollData)
    Win32.SetTimer D.Owner, TIMER_BLINK, 530, 0
    BarBlink D, True
End Sub

Private Sub BarBlink(ByVal D As ScrollData, ByVal Dark As Boolean)
    Dim dc As LongLong
    If D.Blink = Dark Then Exit Sub
    D.Blink = Dark
    dc = Win32.GetDC(D.Owner)
    BarFlip D, dc
    Win32.ReleaseDC D.Owner, dc
End Sub
