Attribute VB_Name = "Glyphs"
' The small signs of the controls: buttons, arrows, check marks, radio buttons, the grip. They have the pixels of Windows' DrawFrameControl at 96 DPI
' and grow with their rectangle. R: left, top, right, bottom. State: Windows' DFCS_ bits.
Option Explicit

Public Const GLYPH_UP As Long = 0          ' the ways of an arrow
Public Const GLYPH_DOWN As Long = 1
Public Const GLYPH_LEFT As Long = 2
Public Const GLYPH_RIGHT As Long = 3
Public Const GLYPH_OFF As Long = 256       ' DFCS_INACTIVE
Public Const GLYPH_PUSHED As Long = 512
Public Const GLYPH_CHECKED As Long = 1024
Public Const GLYPH_THIRD As Long = 8       ' DFCS_BUTTON3STATE: with GLYPH_CHECKED it is the grayed one
Public Const GLYPH_FLAT As Long = 16384

Private Const FACE As Long = 15            ' system colors
Private Const SHADOW As Long = 16
Private Const DARK As Long = 21
Private Const LIGHT As Long = 22
Private Const WHITE As Long = 20
Private Const LINES As Long = 6
Private Const TEXTS As Long = 18

' The side of a check box or radio button at the DPI of Dc.
Public Function GlyphSide(ByVal Dc As LongPtr) As Long
    GlyphSide = (13 * Win32.GetDeviceCaps(Dc, 88) + 48) \ 96
End Function

' Fills a rectangle with a system color.
Public Sub GlyphFill(ByVal Dc As LongPtr, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    Dim r(0 To 3) As Long
    If X2 <= X1 Or Y2 <= Y1 Then Exit Sub
    r(0) = X1: r(1) = Y1: r(2) = X2: r(3) = Y2
    Win32.FillRect Dc, VarPtr(r(0)), Win32.GetSysColorBrush(Color)
End Sub

' A frame of the width Thick inside R, one color at the left and top, another at the right and bottom; R becomes what is inside.
Public Sub GlyphFrame(ByVal Dc As LongPtr, R() As Long, ByVal First As Long, ByVal Last As Long, Optional ByVal Thick As Long = 1)
    GlyphFill Dc, R(0), R(1), R(2) - Thick, R(1) + Thick, First
    GlyphFill Dc, R(0), R(1) + Thick, R(0) + Thick, R(3) - Thick, First
    GlyphFill Dc, R(2) - Thick, R(1), R(2), R(3), Last
    GlyphFill Dc, R(0), R(3) - Thick, R(2) - Thick, R(3), Last
    GlyphShrink R, Thick
End Sub

Public Sub GlyphShrink(R() As Long, ByVal By As Long)
    R(0) = R(0) + By: R(1) = R(1) + By: R(2) = R(2) - By: R(3) = R(3) - By
End Sub

' A brush of every other pixel: 0 where x + y is odd.
Private Function DitherBrush() As LongLong
    Dim bits(0 To 7) As Integer, i As Long, map As LongLong
    For i = 0 To 7: bits(i) = IIf((i And 1) = 0, &H55, &HAA): Next
    map = Win32.CreateBitmap(8, 8, 1, 1, VarPtr(bits(0)))
    DitherBrush = Win32.CreatePatternBrush(map)
    Win32.DeleteObject map
End Function

' Every other pixel white, the rest as a button's face. Odd: the pixels whose x + y is odd are the white ones.
Public Sub GlyphDither(ByVal Dc As LongPtr, R() As Long, ByVal Odd As Boolean)
    Dim brush As LongLong, was As Long
    was = Win32.SaveDC(Dc)
    brush = DitherBrush()
    Win32.SetTextColor Dc, Win32.GetSysColor(IIf(Odd, FACE, WHITE))
    Win32.SetBkColor Dc, Win32.GetSysColor(IIf(Odd, WHITE, FACE))
    Win32.FillRect Dc, VarPtr(R(0)), brush
    Win32.RestoreDC Dc, was
    Win32.DeleteObject brush
End Sub

' Turns the pixels whose x + y is odd into their opposites: the blinking of a scroll bar's thumb.
Public Sub GlyphFlip(ByVal Dc As LongPtr, R() As Long)
    Dim brush As LongLong, was As Long
    was = Win32.SaveDC(Dc)
    brush = DitherBrush()
    Win32.SetTextColor Dc, 0
    Win32.SetBkColor Dc, vbWhite
    Win32.SelectObject Dc, brush
    Win32.BitBlt Dc, R(0), R(1), R(2) - R(0), R(3) - R(1), 0, 0, 0, &H5A0049         ' PATINVERT
    Win32.RestoreDC Dc, was
    Win32.DeleteObject brush
End Sub

' A push button. R becomes what is inside its border.
Public Sub GlyphButton(ByVal Dc As LongPtr, R() As Long, ByVal State As Long)
    If State And GLYPH_FLAT Then
        GlyphFrame Dc, R, LINES, LINES
        GlyphFrame Dc, R, WHITE, WHITE
    ElseIf State And (GLYPH_PUSHED Or GLYPH_CHECKED) Then
        GlyphFrame Dc, R, DARK, WHITE
        GlyphFrame Dc, R, SHADOW, LIGHT
    Else
        GlyphFrame Dc, R, WHITE, DARK
        GlyphFrame Dc, R, LIGHT, SHADOW
    End If
    If State And GLYPH_CHECKED Then GlyphDither Dc, R, True Else GlyphFill Dc, R(0), R(1), R(2), R(3), FACE
End Sub

' A button with an arrow, as on scroll bars. State: GLYPH_UP to GLYPH_RIGHT and more.
Public Sub GlyphScroll(ByVal Dc As LongPtr, R() As Long, ByVal State As Long)
    Dim i(0 To 3) As Long
    i(0) = R(0): i(1) = R(1): i(2) = R(2): i(3) = R(3)
    If State And GLYPH_FLAT Then
        GlyphFrame Dc, i, SHADOW, SHADOW
    ElseIf State And GLYPH_PUSHED Then
        GlyphFrame Dc, i, SHADOW, WHITE
        GlyphFrame Dc, i, DARK, LIGHT
    Else
        GlyphThumb Dc, i
    End If
    GlyphFill Dc, i(0), i(1), i(2), i(3), FACE
    GlyphArrow Dc, R, State
End Sub

' The raised border of scroll bars' buttons and thumbs. R becomes what is inside.
Public Sub GlyphThumb(ByVal Dc As LongPtr, R() As Long)
    GlyphFrame Dc, R, LIGHT, DARK
    GlyphFrame Dc, R, WHITE, SHADOW
End Sub

' The button of a combo box.
Public Sub GlyphCombo(ByVal Dc As LongPtr, R() As Long, ByVal State As Long)
    GlyphScroll Dc, R, (State And Not 3&) Or GLYPH_DOWN
End Sub

' The arrow alone, in the middle of R.
Public Sub GlyphArrow(ByVal Dc As LongPtr, R() As Long, ByVal State As Long)
    Dim n As Long, x As Long, y As Long, k As Long, way As Long
    x = R(2) - R(0): y = R(3) - R(1)
    If x < y Then n = x Else n = y
    If n < 5 Then Exit Sub
    x = R(0) + (x - n) \ 2: y = R(1) + (y - n) \ 2
    If State And GLYPH_PUSHED Then x = x + 1: y = y + 1
    ' k: its height. The numbers are how Windows' font rounds the outlines of the arrows
    k = (5 * n + 4) \ 16 - 1
    If k < 1 Then k = 1
    way = State And 3
    If way < 2 Then
        If n = 8 Then k = 2
        x = x + (15 * n + 4) \ 32 - (n = 8)
        If way = GLYPH_UP Then y = y + (5 * n + 19) \ 16 + (n = 14) Else y = y + (11 * n - 5) \ 16 - k - (n = 14)
    Else
        y = y + (15 * n + 3) \ 32
        If way = GLYPH_LEFT Then x = x + (n + 6) \ 4 Else x = x + (11 * n - 4) \ 16 - k
    End If
    If State And GLYPH_OFF Then
        ArrowAt Dc, x + 1, y + 1, k, way, WHITE
        ArrowAt Dc, x, y, k, way, SHADOW
    Else
        ArrowAt Dc, x, y, k, way, TEXTS
    End If
End Sub

' X, Y: the middle and the top of an arrow up or down, the left and the middle of the others. K: how high it is.
Private Sub ArrowAt(ByVal Dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal K As Long, ByVal Way As Long, ByVal Color As Long)
    Dim i As Long, w As Long
    For i = 0 To K - 1
        If (Way And 1) = 0 Then w = i Else w = K - 1 - i                    ' it gets wider, or narrower
        If Way < 2 Then GlyphFill Dc, X - w, Y + i, X + w + 1, Y + i + 1, Color Else GlyphFill Dc, X + i, Y - w, X + i + 1, Y + w + 1, Color
    Next
End Sub

' A check box, as large as the smaller side of R, in the middle.
Public Sub GlyphCheck(ByVal Dc As LongPtr, R() As Long, ByVal State As Long)
    Dim i(0 To 3) As Long, n As Long, k As Long, a As Long, b As Long, t As Long, x As Long, y As Long, ink As Long, odd As Boolean
    n = Square(R, i)
    odd = ((i(0) + i(1)) And 1) <> 0
    If State And GLYPH_FLAT Then
        GlyphFrame Dc, i, LINES, LINES, 2 * Thickness(n)
    Else
        GlyphFrame Dc, i, SHADOW, WHITE, Thickness(n)
        GlyphFrame Dc, i, DARK, LIGHT, Thickness(n)
    End If
    If State And (GLYPH_PUSHED Or GLYPH_OFF) Then
        GlyphFill Dc, i(0), i(1), i(2), i(3), FACE
    ElseIf (State And (GLYPH_THIRD Or GLYPH_CHECKED)) = (GLYPH_THIRD Or GLYPH_CHECKED) Then
        GlyphDither Dc, i, odd
    Else
        GlyphFill Dc, i(0), i(1), i(2), i(3), 5                              ' COLOR_WINDOW
    End If
    If (State And GLYPH_CHECKED) = 0 Then Exit Sub
    If State And (GLYPH_THIRD Or GLYPH_OFF) Then ink = SHADOW Else ink = TEXTS
    ' the mark: a columns down, b columns up, each t high
    a = (n * 4 + 13) \ 26: b = (n * 8 + 13) \ 26: t = (n * 3 + 3) \ 13
    x = i(0) + (i(2) - i(0) - a - b) \ 2
    y = i(1) + (i(3) - i(1) - b - t + 1) \ 2 + b - a
    For k = 0 To a + b
        GlyphFill Dc, x + k, y, x + k + 1, y + t, ink
        If k < a Then y = y + 1 Else y = y - 1
    Next
End Sub

' A radio button, as large as the smaller side of R, in the middle: rings around a dot. What is outside the circle stays.
Public Sub GlyphRadio(ByVal Dc As LongPtr, R() As Long, ByVal State As Long)
    Dim i(0 To 3) As Long, n As Long, c As Long, was As Long, u As Long, v As Long, k As Long, x As Long, size As Long, radius(0 To 3) As Long
    n = Square(R, i)
    size = n And Not 1&                                                      ' how wide it is: an even number
    i(0) = i(0) + n - size
    ' the squares of the double radius: the outer ring, the inner one, the ground, the dot
    k = 2 * Thickness(n)
    radius(0) = size * size: radius(1) = (size - k) * (size - k): radius(2) = (size - 2 * k) * (size - 2 * k)
    k = 2 * ((n - 4) \ 4)
    If State And GLYPH_CHECKED Then radius(3) = k * k
    For v = 1 - size To size - 1 Step 2
        was = -1: x = 0
        For u = 1 - size To size + 1 Step 2
            c = -1
            If u < size Then c = RadioColor(u, v, radius, State)
            If c <> was Then
                If was >= 0 Then GlyphFill Dc, i(0) + x, i(1) + (v + size - 1) \ 2, i(0) + (u + size - 1) \ 2, i(1) + (v + size + 1) \ 2, was
                was = c: x = (u + size - 1) \ 2
            End If
        Next
    Next
End Sub

' The color of the pixel whose middle is U, V half pixels away from the center; -1: outside.
Private Function RadioColor(ByVal U As Long, ByVal V As Long, Radius() As Long, ByVal State As Long) As Long
    Dim d As Long, lit As Boolean
    d = U * U + V * V
    lit = (U + V > 0) Or (U + V = 0 And V > 0)
    If d > Radius(0) Then
        RadioColor = -1
    ElseIf d > Radius(2) Then
        If State And GLYPH_FLAT Then
            RadioColor = LINES
        ElseIf d > Radius(1) Then
            If lit Then RadioColor = WHITE Else RadioColor = SHADOW
        Else
            If lit Then RadioColor = LIGHT Else RadioColor = DARK
        End If
    ElseIf d > Radius(3) Then
        If State And (GLYPH_PUSHED Or GLYPH_OFF) Then RadioColor = FACE Else RadioColor = 5
    Else
        If State And GLYPH_OFF Then RadioColor = SHADOW Else RadioColor = TEXTS
    End If
End Function

' How wide the lines of a check box or radio button of the size N are.
Private Function Thickness(ByVal N As Long) As Long
    Thickness = N \ 13
    If Thickness < 1 Then Thickness = 1
End Function

' The largest square in the middle of R goes to I; its side.
Private Function Square(R() As Long, I() As Long) As Long
    Dim w As Long, h As Long
    w = R(2) - R(0): h = R(3) - R(1)
    If w < h Then Square = w Else Square = h
    I(0) = R(0) + (w - Square) \ 2: I(1) = R(1) + (h - Square) \ 2
    I(2) = I(0) + Square: I(3) = I(1) + Square
End Function

' The grip in the lower corner of a window that can be sized, the right one or the left one: slanting lines.
Public Sub GlyphGrip(ByVal Dc As LongPtr, R() As Long, Optional ByVal AtLeft As Boolean)
    Dim n As Long, u As Long, k As Long, i As Long, c As Long, x As Long
    GlyphFill Dc, R(0), R(1), R(2), R(3), FACE
    n = R(2) - R(0)
    If R(3) - R(1) < n Then n = R(3) - R(1)
    u = (n + 4) \ 17
    If u < 1 Then u = 1
    n = (3 * n \ (16 * u)) * 4 * u
    For k = 0 To n - 1
        Select Case (k \ u) And 3
        Case 0: c = -1
        Case 3: c = WHITE
        Case Else: c = SHADOW
        End Select
        If c >= 0 Then
            For i = 0 To k
                If AtLeft Then x = R(0) + k - i Else x = R(2) - 1 - k + i
                GlyphFill Dc, x, R(3) - 1 - i, x + 1, R(3) - i, c
            Next
        End If
    Next
End Sub
