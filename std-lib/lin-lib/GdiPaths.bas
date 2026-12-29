Attribute VB_Name = "GdiPaths"
' Lines, curves and shapes as points in sixteenths of a pixel (device coordinates), and which pixels are inside them. The rules are those that were
' measured of Windows' GDI: how it cuts curves into lines, where the points of ellipses and arcs are, and which outline a wide pen has.
Option Explicit

Public Const P_LINE As Long = 0           ' a line leads to the point
Public Const P_START As Long = 1          ' a figure begins
Public Const P_CLOSE As Long = 2          ' and its last point: a line goes back to the first
Public Const P_SIZE As LongLong = 20      ' the bytes of a point

Private Const BOW As Double = 0.5522847498              ' how far the points of a curve are for a quarter of a circle
Private Const TURN As Double = 0.04908738521234052      ' angles are in 32nds of a quarter turn

Public Type GdiPath
    At As LongLong                ' the points: X, Y, P_..., and the direction of the line to it (0, 0: as it is)
    Count As Long
    Room As Long
End Type

Public Sub PathAdd(P As GdiPath, ByVal X As Long, ByVal Y As Long, ByVal Kind As Long)
    Dim a As LongLong, n As Long
    If P.Count = P.Room Then
        n = P.Room * 2 + 64
        a = MemAlloc(n * P_SIZE)
        If P.At <> 0 Then
            MemCopy a, P.At, P.Count * P_SIZE
            MemFree P.At
        End If
        P.At = a: P.Room = n
    End If
    a = P.At + P.Count * P_SIZE
    MemLong(a) = X: MemLong(a + 4) = Y: MemLong(a + 8) = Kind: MemLongLong(a + 12) = 0
    P.Count = P.Count + 1
End Sub

Public Sub PathFree(P As GdiPath)
    If P.At <> 0 Then MemFree P.At
    P.At = 0: P.Count = 0: P.Room = 0
End Sub

' A gets the points of B too, without the first From ones.
Public Sub PathJoin(A As GdiPath, B As GdiPath, ByVal From As Long)
    Dim i As Long, p As LongLong
    For i = From To B.Count - 1
        p = B.At + i * P_SIZE
        PathAdd A, MemLong(p), MemLong(p + 4), MemLong(p + 8)
        MemLongLong(A.At + A.Count * P_SIZE - 8) = MemLongLong(p + 12)
    Next
End Sub

' The path of a rectangle.
Public Sub PathFrame(P As GdiPath, B() As Long)
    PathAdd P, B(2), B(1), P_START
    PathAdd P, B(0), B(1), P_LINE
    PathAdd P, B(0), B(3), P_LINE
    PathAdd P, B(2), B(3), P_LINE Or P_CLOSE
End Sub

' Forgets which lines were curves: GDI does that when it also fills them.
Public Sub PathStraight(P As GdiPath)
    Dim a As LongLong
    For a = P.At To P.At + (P.Count - 1) * P_SIZE Step P_SIZE
        MemLongLong(a + 12) = 0
    Next
End Sub

' The pixels around it: left, top, right, bottom.
Public Sub PathBox(P As GdiPath, B() As Long)
    Dim a As LongLong, i As Long, v As Long
    B(0) = MemLong(P.At): B(1) = MemLong(P.At + 4): B(2) = B(0): B(3) = B(1)
    For a = P.At + P_SIZE To P.At + (P.Count - 1) * P_SIZE Step P_SIZE
        For i = 0 To 1
            v = MemLong(a + i * 4)
            If v < B(i) Then B(i) = v
            If v > B(i + 2) Then B(i + 2) = v
        Next
    Next
    B(0) = (B(0) And -16) \ 16: B(1) = (B(1) And -16) \ 16
    B(2) = (B(2) And -16) \ 16 + 2: B(3) = (B(3) And -16) \ 16 + 2
End Sub

' Its points times a matrix.
Public Sub PathTurn(P As GdiPath, ByVal M11 As Double, ByVal M12 As Double, ByVal M21 As Double, ByVal M22 As Double, ByVal DX As Double, _
    ByVal DY As Double)
    Dim a As LongLong, x As Long, y As Long
    For a = P.At To P.At + (P.Count - 1) * P_SIZE Step P_SIZE
        x = MemLong(a): y = MemLong(a + 4)
        MemLong(a) = Int(x * M11 + y * M21 + DX + 0.5): MemLong(a + 4) = Int(x * M12 + y * M22 + DY + 0.5)
    Next
End Sub

' ---------------------------------------------------------------- curves

Private Function Large(ByVal A As LongLong, ByVal B As LongLong) As LongLong
    A = Abs(A): B = Abs(B)
    If A > B Then Large = A Else Large = B
End Function

' A Bezier curve as lines, from the last point on. The curve is stepped through with differences (half of the first, second and third order); the step is
' halved where it bends much and doubled where it does not, with the rounding of whole numbers that GDI has. Curves of 1024 pixels and more are cut finer.
Public Sub PathCurve(P As GdiPath, ByVal X0 As LongLong, ByVal Y0 As LongLong, ByVal X1 As LongLong, ByVal Y1 As LongLong, _
    ByVal X2 As LongLong, ByVal Y2 As LongLong, ByVal X3 As LongLong, ByVal Y3 As LongLong)
    Dim ax As LongLong, bx As LongLong, cx As LongLong, dx As LongLong, ay As LongLong, by As LongLong, cy As LongLong, dy As LongLong
    Dim steps As LongLong, t As LongLong, ox As LongLong, oy As LongLong, unit As LongLong, half As LongLong, lim As LongLong, wide As LongLong
    Dim high As LongLong, keep As LongLong, fine As Boolean, first As Long
    first = P.Count
    ox = X0: oy = Y0
    If X1 < ox Then ox = X1
    If X2 < ox Then ox = X2
    If X3 < ox Then ox = X3
    If Y1 < oy Then oy = Y1
    If Y2 < oy Then oy = Y2
    If Y3 < oy Then oy = Y3
    wide = X0: high = Y0
    If X1 > wide Then wide = X1
    If X2 > wide Then wide = X2
    If X3 > wide Then wide = X3
    If Y1 > high Then high = Y1
    If Y2 > high Then high = Y2
    If Y3 > high Then high = Y3
    fine = wide - ox >= 16384 Or high - oy >= 16384
    ox = ox And -16: oy = oy And -16
    If fine Then unit = 16777216 Else unit = 1024
    half = 4096
    ax = (X0 - ox) * unit: bx = (X3 - X0) * unit: cx = 6 * (X1 - 2 * X2 + X3) * unit: dx = 6 * (X0 - 2 * X1 + X2) * unit
    ay = (Y0 - oy) * unit: by = (Y3 - Y0) * unit: cy = 6 * (Y1 - 2 * Y2 + Y3) * unit: dy = 6 * (Y0 - 2 * Y1 + Y2) * unit
    steps = 1: lim = IIf(fine, 65536, 65472) * (unit \ 1024): keep = 1
    Do While Large(cx, dx) > lim * keep Or Large(cy, dy) > lim * keep
        keep = keep * 4: steps = steps * 2
        cx = ((cx + dx) And -2) \ 2: bx = ((bx - (cx And -keep) \ keep) And -2) \ 2
        cy = ((cy + dy) And -2) \ 2: by = ((by - (cy And -keep) \ keep) And -2) \ 2
    Loop
    If fine Then
        half = unit \ 2
        cx = (cx And -keep) \ keep: dx = (dx And -keep) \ keep
        cy = (cy And -keep) \ keep: dy = (dy And -keep) \ keep
    Else
        lim = 65472 * 8
        ax = ax * 8: bx = bx * 8: cx = ((cx * 8) And -keep) \ keep: dx = ((dx * 8) And -keep) \ keep
        ay = ay * 8: by = by * 8: cy = ((cy * 8) And -keep) \ keep: dy = ((dy * 8) And -keep) \ keep
    End If
    Do
        Do While Large(cx, dx) > lim Or Large(cy, dy) > lim
            cx = ((cx + dx) And -8) \ 8: bx = ((bx - cx) And -2) \ 2: dx = (dx And -4) \ 4
            cy = ((cy + dy) And -8) \ 8: by = ((by - cy) And -2) \ 2: dy = (dy And -4) \ 4
            steps = steps * 2
        Loop
        Do While (steps And 1) = 0
            If Large(dx, 2 * cx - dx) > lim \ 4 Or Large(dy, 2 * cy - dy) > lim \ 4 Then Exit Do
            bx = 2 * bx + cx: dx = 4 * dx: cx = 8 * cx - dx
            by = 2 * by + cy: dy = 4 * dy: cy = 8 * cy - dy
            steps = steps \ 2
        Loop
        If steps = 1 Then Exit Do
        ax = ax + bx: t = cx: bx = bx + cx: cx = 2 * cx - dx: dx = t
        ay = ay + by: t = cy: by = by + cy: cy = 2 * cy - dy: dy = t
        steps = steps - 1
        PathAdd P, ox + ((ax + half) And -2 * half) \ (2 * half), oy + ((ay + half) And -2 * half) \ (2 * half), P_LINE
    Loop
    PathAdd P, X3, Y3, P_LINE
    ' a wide pen looks at the curve's own directions at its ends
    If P.Count - 1 > first Then LineWay P, first, X1 - X0, Y1 - Y0: LineWay P, P.Count - 1, X3 - X2, Y3 - Y2
End Sub

Private Sub LineWay(P As GdiPath, ByVal I As Long, ByVal DX As Long, ByVal DY As Long)
    MemLong(P.At + I * P_SIZE + 12) = DX: MemLong(P.At + I * P_SIZE + 16) = DY
End Sub

' ---------------------------------------------------------------- shapes; B: their box, left, top, right, bottom

Private Function NearX(ByVal Radius As Double) As Long
    NearX = Int((1 - BOW) * Radius)
End Function

Private Function NearY(ByVal Radius As Double) As Long
    NearY = -Int((BOW - 1) * Radius)
End Function

Public Sub PathEllipse(P As GdiPath, B() As Long)
    PathCorners P, B, (B(2) - B(0)) / 2, (B(3) - B(1)) / 2
End Sub

' W, H: the size of the ellipse whose quarters are the corners. It shrinks as B is smaller than the whole shape's box O (in its exact size).
Public Sub PathRound(P As GdiPath, B() As Long, O() As Double, ByVal W As Double, ByVal H As Double)
    Dim x As Double, y As Double
    x = B(2) - B(0): y = B(3) - B(1)
    If W < O(2) - O(0) Then x = x * W / (O(2) - O(0))
    If H < O(3) - O(1) Then y = y * H / (O(3) - O(1))
    PathCorners P, B, x / 2, y / 2
End Sub

Private Sub PathCorners(P As GdiPath, B() As Long, ByVal RX As Double, ByVal RY As Double)
    Dim x As Long, y As Long, w As Long, h As Long, l As Long, t As Long, r As Long, d As Long
    l = B(0): t = B(1): r = B(2): d = B(3)
    w = Int(RX + 0.5): h = Int(RY + 0.5): x = NearX(IIf(RX * 2 = r - l, RX, w)): y = NearY(IIf(RY * 2 = d - t, RY, h))
    PathAdd P, r, t + h, P_START
    PathCurve P, r, t + h, r, t + y, r - x, t, r - w, t
    If l + w < r - w Then PathAdd P, l + w, t, P_LINE
    PathCurve P, l + w, t, l + x, t, l, t + y, l, IIf(t + h < d - h, t + h, d - h)
    If t + h < d - h Then PathAdd P, l, d - h, P_LINE
    PathCurve P, l, d - h, l, d - y, l + x, d, l + w, d
    If l + w < r - w Then PathAdd P, r - w, d, P_LINE
    PathCurve P, r - w, d, r - x, d, r, d - y, r, IIf(t + h > d - h, t + h, d - h)
    PathEnd P
End Sub

Public Sub PathEnd(P As GdiPath)
    Dim a As LongLong
    a = P.At + P.Count * P_SIZE - P_SIZE + 8
    MemLong(a) = MemLong(a) Or P_CLOSE
End Sub

' Closes every figure of a path.
Public Sub PathCloseAll(P As GdiPath)
    Dim a As LongLong, ends As LongLong
    ends = P.At + P.Count * P_SIZE
    For a = P.At To ends - P_SIZE Step P_SIZE
        If a = ends - P_SIZE Then
            MemLong(a + 8) = MemLong(a + 8) Or P_CLOSE
        ElseIf (MemLong(a + P_SIZE + 8) And P_START) <> 0 Then
            MemLong(a + 8) = MemLong(a + 8) Or P_CLOSE
        End If
    Next
End Sub

' The angle of a direction, and the sine of an angle. GDI takes them from tables, with straight lines between 32 places.
Private Function AngleOf(ByVal X As Double, ByVal Y As Double) As Double
    Dim a As Double, b As Double, q As Double
    a = Abs(X): b = Abs(Y)
    If a = 0 And b = 0 Then Exit Function
    If b <= a Then q = b / a Else q = a / b
    q = q * 32
    a = Atn(Int(q) / 32)
    a = (a + (Atn((Int(q) + 1) / 32) - a) * (q - Int(q))) / TURN
    If b > Abs(X) Then a = 32 - a
    If X < 0 Then a = 64 - a
    If Y < 0 Then a = 128 - a
    If a >= 128 Then a = 0
    AngleOf = a
End Function

Private Function SineOf(ByVal Angle As Double, ByVal Exact As Boolean) As Double
    Dim i As Double, s As Double
    If Exact Then SineOf = Sin(Angle * TURN): Exit Function
    i = Int(Angle)
    s = Sin(i * TURN)
    SineOf = s + (Sin((i + 1) * TURN) - s) * (Angle - i)
End Function

' From the direction of X3, Y3 to that of X4, Y4, against the clock. How: 0 only the line, 1 with lines to the middle, 2 with one between the ends.
Public Sub PathArc(P As GdiPath, B() As Long, O() As Double, ByVal X3 As Double, ByVal Y3 As Double, ByVal X4 As Double, ByVal Y4 As Double, _
    ByVal How As Long)
    Dim w As Double, h As Double, a As Double, e As Double, till As Double, q As Long, exact As Boolean, v(0 To 7) As Double, s As Double, k As Double
    Dim c0 As Double, s0 As Double, c1 As Double, s1 As Double, tx As Double, ty As Double, i As Long, n(0 To 7) As Long, full As Boolean
    w = O(2) - O(0): h = O(3) - O(1)
    a = AngleOf((X3 - O(0) - w / 2) / w, (O(1) + h / 2 - Y3) / h)
    e = AngleOf((X4 - O(0) - w / 2) / w, (O(1) + h / 2 - Y4) / h)
    exact = Abs(e - a) < 32 / 30                           ' (three degrees)
    If e <= a Then e = e + 128
    q = Int(a / 32)
    c0 = SineOf(a + 32, exact): s0 = SineOf(a, exact)
    Do
        till = (q + 1) * 32
        If e < till Then till = e
        c1 = SineOf(till + 32, exact): s1 = SineOf(till, exact)
        v(0) = c0: v(1) = s0: v(6) = c1: v(7) = s1
        If till - a = 32 Then
            v(2) = c0 + BOW * c1: v(3) = s0 + BOW * s1: v(4) = c1 + BOW * c0: v(5) = s1 + BOW * s0
        Else
            ' where the lines meet that touch the curve at its ends, and a part of the way there
            s = s1 * c0 - c1 * s0
            If s = 0 Then s = 1
            tx = (s1 - s0) / s: ty = (c0 - c1) / s
            k = 4 / 3 / (1 + 1 / SineOf((till - a) / 2 + 32, exact))
            v(2) = c0 + k * (tx - c0): v(3) = s0 + k * (ty - s0): v(4) = c1 + k * (tx - c1): v(5) = s1 + k * (ty - s1)
        End If
        ' (a whole quarter is placed as in an ellipse, but not when the arc starts with it at the right or at the bottom, or ends with it at
        ' the top or at the left)
        full = till - a = 32 And (P.Count > 1 Or a = 32 Or a = 64) And (till < e Or (Int(e) And 127) = 0 Or (Int(e) And 127) = 96)
        For i = 0 To 6 Step 2
            n(i) = ArcPlace(B(0), B(2), v(i), full And (i = 2 Or i = 4), False)
            n(i + 1) = ArcPlace(B(1), B(3), -v(i + 1), full And (i = 2 Or i = 4), True)
        Next
        If P.Count = 0 Then PathAdd P, n(0), n(1), P_START
        PathCurve P, n(0), n(1), n(2), n(3), n(4), n(5), n(6), n(7)
        If till = e Then Exit Do
        a = till: q = q + 1: c0 = c1: s0 = s1
    Loop
    If How = 1 Then PathAdd P, (B(0) + B(2)) \ 2, (B(1) + B(3)) \ 2, P_LINE
    If How <> 0 Then PathEnd P
End Sub

' V (-1 to 1) of the way from the middle of A and B to the end. Full: a point of a whole quarter, placed as those of an ellipse.
Private Function ArcPlace(ByVal A As Long, ByVal B As Long, ByVal V As Double, ByVal Full As Boolean, ByVal Down As Boolean) As Long
    Dim r As Double, near As Long
    r = (B - A) / 2
    If Full And Abs(V) < 0.99 Then
        If Down Then near = NearY(r) Else near = NearX(r)
        If V < 0 Then ArcPlace = A + near Else ArcPlace = B - near
    Else
        ArcPlace = Int(A + r + r * V + 0.5)
    End If
End Function

' ---------------------------------------------------------------- wide pens

' A pen's size as GDI rounds it: half of it is a whole number, and a small round pen has whole pixels.
Public Function PenUnits(ByVal Size As Double, ByVal Round As Boolean) As Long
    If Round And Size < 103.5 Then PenUnits = ((Int(Size + 0.5) + 8) \ 16) * 16 Else PenUnits = 2 * Int(Size / 2 + 0.5)
End Function

' The corners of a round pen, against the clock from the top. (Those of the smallest pens are GDI's own.)
Private Sub PenShape(P As GdiPath, ByVal Wide As Long, ByVal High As Long)
    Dim w As Long, h As Long, i As Long, v As Variant, a As LongLong, q As GdiPath
    w = Wide \ 2: h = High \ 2
    Select Case IIf(w = h, h, 0)
    Case 8: v = Array(0, -7, -7, 0)
    Case 16: v = Array(-7, -15, -15, 0, -7, 15)
    Case 24: v = Array(-7, -23, -23, -7, -23, 7, -7, 23)
    Case 32: v = Array(-7, -31, -23, -23, -31, -7, -31, 7, -23, 23, -7, 31)
    Case 40: v = Array(-7, -39, -23, -31, -31, -23, -39, -7, -39, 7, -31, 23, -23, 31, -7, 39)
    Case 48: v = Array(-7, -47, -23, -39, -39, -23, -47, -7, -47, 7, -39, 23, -23, 39, -7, 47)
    Case Else
        PathAdd P, 0, 1 - h, P_LINE
        PathCurve P, 1, 1 - h, 1 + Int(-BOW * w), 1 - h, 1 - w, 1 - Int(BOW * h), 1 - w, 1
        MemLong(P.At + P.Count * P_SIZE - P_SIZE + 4) = 0
        ' (the quarter to the right of the top, turned)
        PathCurve q, w - 1, 1, w - 1, 1 - Int(BOW * h), Int(BOW * w), 1 - h, -1, 1 - h
        For i = 0 To q.Count - 2
            PathAdd P, -MemLong(q.At + i * P_SIZE), -MemLong(q.At + i * P_SIZE + 4), P_LINE
        Next
        PathFree q
    End Select
    If P.Count = 0 Then
        For i = 0 To UBound(v) Step 2: PathAdd P, v(i), v(i + 1), P_LINE: Next
    End If
    For i = 0 To P.Count - 1
        a = P.At + i * P_SIZE
        PathAdd P, -MemLong(a), -MemLong(a + 4), P_LINE
    Next
End Sub

' A corner's coordinate where a line begins or ends: on half pixels, and farther out than between two lines.
Private Function Outer(ByVal V As Long) As Long
    Outer = Sgn(V) * (((Abs(V) + 5) \ 8) * 8)
End Function

' How far the frame of a rectangle reaches from the middle of the pen; its upright lines are a little thinner.
Public Function PenEdge(ByVal Wide As Long, ByVal Upright As Boolean) As Long
    Dim h As Long
    h = Wide \ 2 - 1
    If Upright And h > 48 Then h = h - 1
    If Wide > 0 Then PenEdge = Outer(h)
End Function

' The corner of the pen that is farthest to the left of a direction.
Private Function LeftCorner(Pen As GdiPath, ByVal DX As LongLong, ByVal DY As LongLong) As Long
    Dim i As Long, x As Long, y As Long, v As LongLong, best As LongLong, bx As Long, by As Long, further As Boolean
    best = -1
    If DX = 0 And DY = 0 Then DX = 1
    For i = 0 To Pen.Count - 1
        x = MemLong(Pen.At + i * P_SIZE): y = MemLong(Pen.At + i * P_SIZE + 4)
        x = x + Sgn(x): y = y + Sgn(y)
        v = DY * x - DX * y
        If v = best Then further = IIf(y = 0 And bx * by > 0 Or by = 0 And x * y > 0, x < bx, x > bx Or x = bx And y > by)
        If v > best Or v = best And further Then best = v: bx = x: by = y: LeftCorner = i
    Next
End Function

' What the lines of P cover with a pen: a figure around each open one, two for a closed one. To be filled with mode 2.
Public Sub PathWiden(P As GdiPath, Area As GdiPath, ByVal Wide As Long, ByVal High As Long)
    Dim pen As GdiPath, a As LongLong, x As Long, y As Long, one As GdiPath, closed As Boolean
    PenShape pen, Wide, High
    For a = P.At To P.At + (P.Count - 1) * P_SIZE Step P_SIZE
        If (MemLong(a + 8) And P_START) <> 0 And one.Count > 0 Then
            WidenOne pen, one, Area, closed
            one.Count = 0
        End If
        closed = (MemLong(a + 8) And P_CLOSE) <> 0
        ' (points that do not move are left out)
        If one.Count = 0 Or x <> MemLong(a) Or y <> MemLong(a + 4) Then
            x = MemLong(a): y = MemLong(a + 4)
            PathAdd one, x, y, P_LINE
            MemLongLong(one.At + one.Count * P_SIZE - 8) = MemLongLong(a + 12)
        End If
    Next
    If one.Count > 0 Then WidenOne pen, one, Area, closed
    PathFree one
    PathFree pen
End Sub

Private Sub WidenOne(Pen As GdiPath, P As GdiPath, Area As GdiPath, ByVal Closed As Boolean)
    Dim n As Long, i As Long, v() As Long, a As LongLong, half As Long, c As Long
    half = Pen.Count \ 2
    If P.Count = 1 Then
        PathAdd P, MemLong(P.At), MemLong(P.At + 4), P_LINE                     ' a point: as a line to the right
        Closed = False
    End If
    a = P.At + (P.Count - 1) * P_SIZE
    If Closed Then If MemLongLong(a) <> MemLongLong(P.At) Then PathAdd P, MemLong(P.At), MemLong(P.At + 4), P_LINE
    n = P.Count - 1                                                            ' the lines (0 to n - 1), and their corners at the left
    ReDim v(0 To n)
    For i = 0 To n - 1: v(i) = CornerOf(Pen, P.At + i * P_SIZE): Next
    c = Area.Count
    If Closed Then
        For i = 0 To n - 1: Bend Pen, P, Area, i, (i + n - 1) Mod n, i, v, half: Next
        FigureEnd Area, c
        c = Area.Count
        For i = n - 1 To 0 Step -1: Bend Pen, P, Area, i, i, (i + n - 1) Mod n, v, 0: Next
    Else
        Around Pen, P, Area, 0, v(0), v(0) + half, False
        For i = 1 To n - 1: Bend Pen, P, Area, i, i - 1, i, v, half: Next
        Around Pen, P, Area, n, v(n - 1) + half, v(n - 1), False
        For i = n - 1 To 1 Step -1: Bend Pen, P, Area, i, i, i - 1, v, 0: Next
    End If
    FigureEnd Area, c
End Sub

' The left corner for the line from the point at A on.
Private Function CornerOf(Pen As GdiPath, ByVal A As LongLong) As Long
    Dim b As LongLong
    b = A + P_SIZE
    If MemLongLong(b + 12) <> 0 Then
        CornerOf = LeftCorner(Pen, MemLong(b + 12), MemLong(b + 16))
    Else
        CornerOf = LeftCorner(Pen, CLngLng(MemLong(b)) - MemLong(A), CLngLng(MemLong(b + 4)) - MemLong(A + 4))
    End If
End Function

Private Sub FigureEnd(Area As GdiPath, ByVal First As Long)
    MemLong(Area.At + First * P_SIZE + 8) = P_START
    PathEnd Area
End Sub

' One side of the pen (Side: 0 the left one, half of its corners the right one) at point I, on the way from line L1 to line L2.
' Outside a bend it goes around the pen, inside over the point itself.
Private Sub Bend(Pen As GdiPath, P As GdiPath, Area As GdiPath, ByVal I As Long, ByVal L1 As Long, ByVal L2 As Long, V() As Long, ByVal Side As Long)
    Dim a As LongLong, b As LongLong, turn As LongLong, x As Long, y As Long
    If V(L1) = V(L2) Then PenCorner Pen, P, Area, I, V(L1) + Side: Exit Sub
    a = P.At + L1 * P_SIZE: b = P.At + L2 * P_SIZE
    turn = (CLngLng(MemLong(a + P_SIZE)) - MemLong(a)) * (CLngLng(MemLong(b + P_SIZE + 4)) - MemLong(b + 4)) _
        - (CLngLng(MemLong(a + P_SIZE + 4)) - MemLong(a + 4)) * (CLngLng(MemLong(b + P_SIZE)) - MemLong(b))
    If turn = 0 Then                                       ' straight back: over the right side, but the way down or to the left along an axis
        x = MemLong(a + P_SIZE) - MemLong(a): y = MemLong(a + P_SIZE + 4) - MemLong(a + 4)
        If Side = 0 Then x = -x: y = -y
        If (x = 0 And y > 0 Or y = 0 And x < 0) = (Side = 0) Then turn = 1
    End If
    If turn > 0 Then
        PenCorner Pen, P, Area, I, V(L1) + Side
        PathAdd Area, MemLong(P.At + I * P_SIZE), MemLong(P.At + I * P_SIZE + 4), P_LINE
        PenCorner Pen, P, Area, I, V(L2) + Side
    Else
        Around Pen, P, Area, I, V(L1) + Side, V(L2) + Side, Side = 0
    End If
End Sub

Private Sub PenCorner(Pen As GdiPath, P As GdiPath, Area As GdiPath, ByVal I As Long, ByVal K As Long)
    Dim a As LongLong, b As LongLong
    a = P.At + I * P_SIZE: b = Pen.At + (K Mod Pen.Count) * P_SIZE
    PathAdd Area, MemLong(a) + Outer(MemLong(b)), MemLong(a + 4) + Outer(MemLong(b + 4)), P_LINE
End Sub

' The pen's corners from K1 to K2 at point I. Joint: at the left side of a bend the corner past the middle of
' the pen's left or right end comes twice. The corners are a sixteenth farther out unless the point is the middle of a pixel.
Private Sub Around(Pen As GdiPath, P As GdiPath, Area As GdiPath, ByVal I As Long, ByVal K1 As Long, ByVal K2 As Long, ByVal Joint As Boolean)
    Dim a As LongLong, b As LongLong, k As Long, last As Long, x As Long, y As Long
    a = P.At + I * P_SIZE
    K1 = K1 Mod Pen.Count: K2 = K2 Mod Pen.Count
    PenCorner Pen, P, Area, I, K1
    k = K1: last = MemLong(Pen.At + K1 * P_SIZE + 4)
    Do
        k = (k + 1) Mod Pen.Count
        b = Pen.At + k * P_SIZE
        If k = K2 Then If Not (Joint And last * MemLong(b + 4) <= 0 And last <> 0) Then Exit Do
        x = MemLong(b): y = MemLong(b + 4)
        If ((MemLong(a) Or MemLong(a + 4)) And 15) <> 0 Then x = x + Sgn(x): y = y + Sgn(y)
        PathAdd Area, MemLong(a) + x, MemLong(a + 4) + y, P_LINE
        last = MemLong(b + 4)
    Loop Until k = K2
    PenCorner Pen, P, Area, I, K2
End Sub

' The same with a pen of ExtCreatePen, whose ends or corners are not round. Ends: 0 round, 1 square, 2 flat; Joins: 0 round, 1 cut off, 2 sharp.
' Each line is a box and each corner a figure of its own, all of them round the same way.
Public Sub PathEdged(P As GdiPath, Area As GdiPath, ByVal Wide As Long, ByVal High As Long, ByVal Ends As Long, ByVal Joins As Long)
    Dim a As LongLong, first As LongLong, last As LongLong, stops As LongLong, n0(0 To 1) As Double, n1(0 To 1) As Double, n2(0 To 1) As Double
    Dim closed As Boolean, some As Boolean
    stops = P.At + P.Count * P_SIZE
    first = P.At
    Do While first < stops
        last = first
        Do While last + P_SIZE < stops
            If (MemLong(last + P_SIZE + 8) And P_START) <> 0 Then Exit Do
            last = last + P_SIZE
        Loop
        closed = (MemLong(last + 8) And P_CLOSE) <> 0
        some = False
        For a = first To last - IIf(closed, 0, P_SIZE) Step P_SIZE
            If Edge(Area, a, IIf(a = last, first, a + P_SIZE), Wide, High, n2) Then
                If some Then
                    Corner Area, a, Wide, High, Joins, n1, n2
                Else
                    n0(0) = n2(0): n0(1) = n2(1)
                    If Not closed Then Ending Area, a, Wide, High, Ends, -n2(1), n2(0)
                End If
                n1(0) = n2(0): n1(1) = n2(1)
                some = True
            End If
        Next
        If Not some Then
            If Ends <> 2 Then n1(0) = 0: n1(1) = -1: Ending Area, first, Wide, High, Ends, 1, 0: Ending Area, first, Wide, High, Ends, -1, 0
        ElseIf closed Then
            Corner Area, first, Wide, High, Joins, n1, n0
        Else
            Ending Area, last, Wide, High, Ends, n1(1), -n1(0)
        End If
        first = last + P_SIZE
    Loop
End Sub

' The box around the line from the point at A to that at B. N: the direction to its side, for a pen of the size 1. False: there is no line.
Private Function Edge(Area As GdiPath, ByVal A As LongLong, ByVal B As LongLong, ByVal Wide As Long, ByVal High As Long, N() As Double) As Boolean
    Dim x As Double, y As Double, l As Double
    x = (CDbl(MemLong(B)) - MemLong(A)) / Wide: y = (CDbl(MemLong(B + 4)) - MemLong(A + 4)) / High
    l = Sqr(x * x + y * y)
    If l = 0 Then Exit Function
    N(0) = -y / l: N(1) = x / l
    SideOf Wide, High, N, x, y
    Beside Area, A, x, y, P_START
    Beside Area, B, x, y, P_LINE
    Beside Area, B, -x, -y, P_LINE
    Beside Area, A, -x, -y, P_LINE
    PathEnd Area
    Edge = True
End Function

' How far the box reaches to that side: on half pixels, as GDI has it. The smallest pens have their own corners.
Private Sub SideOf(ByVal Wide As Long, ByVal High As Long, N() As Double, ByRef X As Double, ByRef Y As Double)
    Dim pen As GdiPath, a As LongLong
    X = N(0) * Wide / 2: Y = N(1) * High / 2
    If Wide = High And Wide <= 48 Then
        PenShape pen, Wide, High
        a = pen.At + LeftCorner(pen, N(1) * 1000, -N(0) * 1000) * P_SIZE
        X = Outer(MemLong(a)): Y = Outer(MemLong(a + 4))
        If X * N(0) + Y * N(1) < 0 Then X = -X: Y = -Y
        PathFree pen
    Else
        X = Sgn(X) * Int((Abs(X) + 2) / 8) * 8: Y = Sgn(Y) * Int((Abs(Y) + 2) / 8) * 8
    End If
End Sub

' A point as far from the one at A as X, Y.
Private Sub Beside(Area As GdiPath, ByVal A As LongLong, ByVal X As Double, ByVal Y As Double, ByVal Kind As Long)
    PathAdd Area, Int(MemLong(A) + X + 0.5), Int(MemLong(A + 4) + Y + 0.5), Kind
End Sub

' The end of a line that comes in the direction DX, DY.
Private Sub Ending(Area As GdiPath, ByVal A As LongLong, ByVal Wide As Long, ByVal High As Long, ByVal Ends As Long, ByVal DX As Double, _
    ByVal DY As Double)
    Dim w As Double, h As Double
    If Ends = 0 Then Dab Area, A, Wide, High
    If Ends <> 1 Then Exit Sub
    w = Wide / 2: h = High / 2
    Beside Area, A, -DY * w, DX * h, P_START
    Beside Area, A, (DX - DY) * w, (DX + DY) * h, P_LINE
    Beside Area, A, (DX + DY) * w, (DY - DX) * h, P_LINE
    Beside Area, A, DY * w, -DX * h, P_LINE
    PathEnd Area
End Sub

' What is missing outside a bend between two lines with the sides N1 and N2.
Private Sub Corner(Area As GdiPath, ByVal A As LongLong, ByVal Wide As Long, ByVal High As Long, ByVal Joins As Long, N1() As Double, N2() As Double)
    Dim s As Double, c As Double, w As Double, h As Double
    If Joins = 0 Then Dab Area, A, Wide, High: Exit Sub
    s = Sgn(N1(1) * N2(0) - N1(0) * N2(1)): c = 1 + N1(0) * N2(0) + N1(1) * N2(1)
    If s = 0 Then Exit Sub
    w = Wide / 2: h = High / 2
    PathAdd Area, MemLong(A), MemLong(A + 4), P_START
    If s > 0 Then Beside Area, A, N1(0) * w, N1(1) * h, P_LINE Else Beside Area, A, -N2(0) * w, -N2(1) * h, P_LINE
    If Joins = 2 And c > 0.02 Then Beside Area, A, s * (N1(0) + N2(0)) / c * w, s * (N1(1) + N2(1)) / c * h, P_LINE        ' (at most ten times as long as wide)
    If s > 0 Then Beside Area, A, N2(0) * w, N2(1) * h, P_LINE Else Beside Area, A, -N1(0) * w, -N1(1) * h, P_LINE
    PathEnd Area
End Sub

' The round pen itself at a point.
Private Sub Dab(Area As GdiPath, ByVal A As LongLong, ByVal Wide As Long, ByVal High As Long)
    Dim pen As GdiPath, i As Long
    PenShape pen, Wide, High
    For i = 0 To pen.Count - 1
        PathAdd Area, MemLong(A) + MemLong(pen.At + i * P_SIZE), MemLong(A + 4) + MemLong(pen.At + i * P_SIZE + 4), IIf(i = 0, P_START, P_LINE)
    Next
    PathEnd Area
    PathFree pen
End Sub

' ---------------------------------------------------------------- filling

Private Type GdiEdge
    X As Long                     ' the first pixel that is right of it on the line of now
    Rest As LongLong              ' how far it is past the pixel before, in parts of Den
    Whole As Long                 ' both change by so much from line to line
    Part As LongLong
    Den As LongLong
    Last As Long                  ' its last line
    Way As Long                   ' 1 down, -1 up
    After As Long                 ' the next one that starts on the same line, -1 none
End Type

' Gives Dc the rows of the pixels whose middle is inside: Mode 1 (ALTERNATE) between each two edges, 2 (WINDING) where more go down than up or the other way.
Public Sub PathFill(P As GdiPath, ByVal Dc As GdiDc, ByVal Mode As Long)
    Dim e() As GdiEdge, starts() As Long, act() As Long, n As Long, count As Long, box(0 To 3) As Long, y1 As Long, y2 As Long, y As Long
    Dim a As LongLong, x As Long, y0 As Long, x0 As Long, py As Long, i As Long, k As Long, t As Long, kind As Long, sum As Long, from As Long
    PathBox P, box
    Dc.SeenLines y1, y2
    If box(1) > y1 Then y1 = box(1)
    If box(3) < y2 Then y2 = box(3)
    If y1 >= y2 Then Exit Sub
    ReDim e(0 To P.Count * 2), act(0 To P.Count * 2), starts(0 To y2 - y1)
    For i = 0 To y2 - y1: starts(i) = -1: Next
    For a = P.At To P.At + (P.Count - 1) * P_SIZE Step P_SIZE
        kind = MemLong(a + 8)
        If (kind And P_START) <> 0 Then
            If a > P.At Then AddEdge e, starts, n, x, py, x0, y0, y1, y2
            x0 = MemLong(a): y0 = MemLong(a + 4)
        Else
            AddEdge e, starts, n, x, py, MemLong(a), MemLong(a + 4), y1, y2
        End If
        x = MemLong(a): py = MemLong(a + 4)
    Next
    AddEdge e, starts, n, x, py, x0, y0, y1, y2
    For y = y1 To y2 - 1
        ' those that are over go, the others take a step
        k = 0
        For i = 0 To count - 1
            t = act(i)
            If e(t).Last >= y Then
                e(t).X = e(t).X + e(t).Whole
                e(t).Rest = e(t).Rest + e(t).Part
                If e(t).Rest >= e(t).Den Then e(t).Rest = e(t).Rest - e(t).Den: e(t).X = e(t).X + 1
                act(k) = t: k = k + 1
            End If
        Next
        t = starts(y - y1)
        Do While t >= 0
            act(k) = t: k = k + 1
            t = e(t).After
        Loop
        count = k
        For i = 1 To count - 1
            t = act(i): x = e(t).X
            k = i - 1
            Do While k >= 0
                If e(act(k)).X <= x Then Exit Do
                act(k + 1) = act(k)
                k = k - 1
            Loop
            act(k + 1) = t
        Next
        sum = 0
        For i = 0 To count - 1
            t = act(i)
            If sum = 0 Then from = e(t).X
            If Mode = 1 Then sum = 1 - sum Else sum = sum + e(t).Way
            If sum = 0 Then If from < e(t).X Then Dc.Span from, e(t).X, y
        Next
    Next
End Sub

Private Sub AddEdge(E() As GdiEdge, Starts() As Long, ByRef N As Long, ByVal X1 As LongLong, ByVal Y1 As LongLong, ByVal X2 As LongLong, _
    ByVal Y2 As LongLong, _
    ByVal Top As Long, ByVal Bottom As Long)
    Dim t As LongLong, way As Long, first As LongLong, last As LongLong, num As LongLong
    way = 1
    If Y1 > Y2 Then t = X1: X1 = X2: X2 = t: t = Y1: Y1 = Y2: Y2 = t: way = -1
    first = ((Y1 + 15) And -16) \ 16
    last = ((Y2 + 15) And -16) \ 16 - 1
    If first < Top Then first = Top
    If last > Bottom - 1 Then last = Bottom - 1
    If first > last Then Exit Sub
    X2 = X2 - X1: Y2 = Y2 - Y1
    num = X1 * Y2 + (first * 16 - Y1) * X2 - 1
    t = Y2 * 16
    With E(N)
        .Den = t
        .X = FloorDiv(num, t) + 1
        .Rest = num - (.X - 1) * t
        .Whole = FloorDiv(X2, Y2)
        .Part = (X2 - .Whole * Y2) * 16
        .Last = last: .Way = way
        .After = Starts(first - Top)
    End With
    Starts(first - Top) = N
    N = N + 1
End Sub

Private Function FloorDiv(ByVal A As LongLong, ByVal B As LongLong) As LongLong
    FloorDiv = A \ B
    If A < 0 Then If FloorDiv * B <> A Then FloorDiv = FloorDiv - 1
End Function
