VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiDc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A device context: what is selected, the colors and modes, the mapping of coordinates, the clipping, and the drawing itself on the pixels of a
' bitmap. Three kinds of coordinates: those of the program (logical), those of the device, and those of the bitmap (the device's moved by mOrgX
' and mOrgY, for a window inside the picture of its top window).
Option Explicit
Inherits GdiThing

Private Type DcState              ' what SaveDC keeps
    Pen As GdiPen
    Brush As GdiBrush
    Font As GdiThing
    Map As GdiBitmap
    Clip As GdiRegion             ' in the device's coordinates; Nothing: all
    Fore As Long                  ' the text color, blue highest, as all colors of the program
    Back As Long
    Mode As Long                  ' TRANSPARENT 1, OPAQUE 2
    Align As Long                 ' where a text goes: TA_RIGHT 2, TA_RTLREADING 256 ...
    Rop As Long
    Stretch As Long
    Fill As Long                  ' ALTERNATE 1, WINDING 2
    MapMode As Long
    WinX As Long
    WinY As Long
    WinW As Long
    WinH As Long
    ViewX As Long
    ViewY As Long
    ViewW As Long
    ViewH As Long
    X As Long                     ' the current position
    Y As Long
    BrushX As Long
    BrushY As Long
    World As Boolean              ' a metafile's own mapping (SetWorld) in place of all that
    M11 As Double                 ' x and y become x * M11 + y * M21 + DX, x * M12 + y * M22 + DY
    M12 As Double
    M21 As Double
    M22 As Double
    DX As Double
    DY As Double
End Type

Private Type BlitAxis             ' the columns or the rows of a copy to another size, in the coordinates of the bitmaps
    D As Long                     ' where the picture begins
    N As Long                     ' and how many there are, more than 0
    S As Long                     ' the same of the source
    M As Long
    Turned As Boolean             ' the first here is the last there
    Near As Boolean               ' only one more or less: copied straight, the last one again or not at all
    Flip As Long                  ' the first and the last column there together: a turned column is so much less the straight one
    Size As Long                  ' how many the source has
End Type

Private Type BlitPlan             ' a copy with an operation (Blit)
    S As GdiBitmap
    X As BlitAxis
    Y As BlitAxis
    Same As Boolean               ' of the same size
    Mode As Long                  ' how pixels that are too many are left out (SetStretchBltMode)
    Rop As Long
    K0 As Long                    ' a pixel becomes K0 Xor (K1 And D) Xor (K2 And S) Xor (K3 And D And S)
    K1 As Long
    K2 As Long
    K3 As Long
    Tile As LongLong              ' a brush of more than one color: the word of each of its pixels
    One As Long                   ' the color that becomes 1 in a bitmap of 1 bit
    Early As Boolean              ' the source's words are made those of the picture before columns and rows are joined
    Cols As LongLong              ' for each column of Box the first and the last column of the source
    Box(0 To 3) As Long           ' the places that have pixels in the source
End Type

Private mNow As DcState
Private mSaved() As DcState
Private mDeep As Long             ' how many are saved

Private mOrgX As Long
Private mOrgY As Long
Private mArea As GdiRects         ' what may be drawn on, in the bitmap's coordinates
Private mClip As GdiRects         ' the same within the clipping region: all drawing goes only there
Private mL As Long                ' the box around it
Private mT As Long
Private mR As Long
Private mB As Long
Private mWindow As Boolean        ' made by GdiWindowDc: no bitmap can be selected

Private mDepth As Long            ' of the bitmap
Private mGrain As Long            ' the pixels of hatches and dashes are so many wide and high: more than 1 on paper
Private mPhase As LongLong        ' how far the pattern of a dashed line has gone, in pixels
Private mOnward As Boolean         ' ... and the next figure goes on with it
Private mSolid As Boolean         ' the pen is wider than the shape: all of it has the pen's color
Private mMaking As Boolean        ' lines and shapes are kept in mPath and not drawn (BeginPath)
Private mPath As GdiPath
Private mOpen As Boolean          ' its last figure can go on
Private mGather As Boolean        ' Span only notes in mStroke what it would draw
Private mStroke As GdiRects
Private mDash As Long             ' the pattern: a bit for each three pixels, 0 for a whole line
Private mGapAnd As Long           ' the ink between the dashes
Private mGapXor As Long
' The ink. A pixel D becomes (D And mAnd) Xor mXor, or as the tile says for its place: And and Xor of each of its pixels.
Private mAnd As Long
Private mXor As Long
Private mTiled As Boolean
Private mTile As LongLong
Private mTileRoom As LongLong
Private mTileW As Long
Private mTileH As Long
Private mTileReady As Boolean     ' the tile is that of the brush with the colors and modes of now

Friend Property Get Kind() As Long
    Kind = 3
End Property

Private Sub Class_Initialize()
    mNow.Back = &HFFFFFF: mNow.Mode = 2: mNow.Rop = 13: mNow.Stretch = 1: mNow.Fill = 1: mNow.MapMode = 1
    mNow.WinW = 1: mNow.WinH = 1: mNow.ViewW = 1: mNow.ViewH = 1
    mGrain = 1
    Set mNow.Pen = StockPen(7)
    Set mNow.Brush = StockBrush(0)
End Sub

Private Sub Class_Terminate()
    RectsFree mArea
    RectsFree mClip
    PathFree mPath
    If mTile <> 0 Then MemFree mTile
End Sub

' ---------------------------------------------------------------- what is drawn on

' Draws on the bitmap, all of it.
Friend Sub UseBitmap(ByVal Map As GdiBitmap)
    Set mNow.Map = Map
    mDepth = Map.Depth
    mTileReady = False
    RectsOne mArea, 0, 0, Map.Wide, Map.High
    Reclip
End Sub

' Draws on a part of a bitmap: its corner, and Count RECTs in the bitmap's coordinates.
Friend Sub UseArea(ByVal Map As GdiBitmap, ByVal OrgX As Long, ByVal OrgY As Long, ByVal Rects As LongLong, ByVal Count As Long)
    Dim i As Long, one As GdiRects, sum As GdiRects, whole As GdiRects
    Set mNow.Map = Map
    mDepth = Map.Depth
    mWindow = True: mTileReady = False
    Map.Sheet = True
    mOrgX = OrgX: mOrgY = OrgY
    ' (the RECTs may come in any order)
    For i = 0 To Count - 1
        RectsOne one, MemLong(Rects + i * 16^), MemLong(Rects + i * 16^ + 4), MemLong(Rects + i * 16^ + 8), MemLong(Rects + i * 16^ + 12)
        RectsCombine sum, whole, one, 2
        RectsCopy whole, sum.At, sum.Count
    Next
    RectsOne one, 0, 0, Map.Wide, Map.High
    RectsCombine mArea, whole, one, 1
    RectsFree one
    RectsFree sum
    RectsFree whole
    Reclip
End Sub

Private Sub Reclip()
    Dim r As GdiRects
    If mNow.Clip Is Nothing Then
        RectsCopy mClip, mArea.At, mArea.Count
    Else
        mNow.Clip.Give r
        If mOrgX = 0 And mOrgY = 0 Then
            RectsCombine mClip, mArea, r, 1
        Else
            Dim moved As GdiRects
            RectsCopy moved, r.At, r.Count
            RectsMove moved, mOrgX, mOrgY
            RectsCombine mClip, mArea, moved, 1
            RectsFree moved
        End If
    End If
    FindBox
End Sub

Private Sub FindBox()
    Dim i As Long, a As LongLong
    mL = 0: mT = 0: mR = 0: mB = 0
    If mClip.Count = 0 Then Exit Sub
    mL = 2147483647
    mT = MemLong(mClip.At + 4)
    mB = MemLong(mClip.At + mClip.Count * 16^ - 4)
    For i = 0 To mClip.Count - 1
        a = mClip.At + i * 16^
        If MemLong(a) < mL Then mL = MemLong(a)
        If MemLong(a + 8) > mR Then mR = MemLong(a + 8)
    Next
End Sub

Friend Property Get Map() As GdiBitmap
    Set Map = mNow.Map
End Property

Friend Property Get OrgX() As Long
    OrgX = mOrgX
End Property

Friend Property Get OrgY() As Long
    OrgY = mOrgY
End Property

' For a context that is no picture (PdfDc): what GetDeviceCaps says, when it is something else than for the screen.
Friend Function Cap(ByVal Index As Long, ByRef Value As Long) As Boolean
End Function

' And a context with the pixels of a part of it, for copying from.
Friend Function Shown(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long) As GdiDc
    Set Shown = Me
End Function

Friend Property Let Grain(ByVal Size As Long)
    mGrain = Size
End Property

Friend Property Get Pen() As GdiPen
    Set Pen = mNow.Pen
End Property

Friend Property Get Brush() As GdiBrush
    Set Brush = mNow.Brush
End Property

Friend Property Get Clip() As GdiRegion
    Set Clip = mNow.Clip
End Property

Friend Sub Position(ByRef X As Long, ByRef Y As Long, ByRef BrushX As Long, ByRef BrushY As Long)
    X = mNow.X: Y = mNow.Y: BrushX = mNow.BrushX: BrushY = mNow.BrushY
End Sub

' ---------------------------------------------------------------- what is selected

' What was selected before comes back, 0 when it does not work.
Friend Function Pick(ByVal T As GdiThing) As LongLong
    Dim old As GdiThing
    If T Is Nothing Then Exit Function
    Select Case T.Kind
    Case 1
        Set old = mNow.Pen
        Set mNow.Pen = T
    Case 2
        Set old = mNow.Brush
        Set mNow.Brush = T
        mTileReady = False
    Case 6
        Set old = mNow.Font
        Set mNow.Font = T
    Case 7
        If mWindow Then Exit Function
        Set old = mNow.Map
        UseBitmap T
    Case 8
        Pick = ClipTo(T, 5)
        Exit Function
    Case Else
        Exit Function
    End Select
    If Not old Is Nothing Then Pick = old.Handle
End Function

Friend Property Get Font() As GdiThing
    If mNow.Font Is Nothing Then Set mNow.Font = ThingAt(Gdi.GetStockObject(13))
    Set Font = mNow.Font
End Property

Friend Property Get Fore() As Long
    Fore = mNow.Fore
End Property

Friend Property Let Fore(ByVal Color As Long)
    mNow.Fore = PlainColor(Color)
    mTileReady = False
End Property

Friend Property Get Back() As Long
    Back = mNow.Back
End Property

Friend Property Let Back(ByVal Color As Long)
    mNow.Back = PlainColor(Color)
    mTileReady = False
End Property

Friend Property Get Mode() As Long
    Mode = mNow.Mode
End Property

Friend Property Let Mode(ByVal NewMode As Long)
    mNow.Mode = NewMode
    mTileReady = False
End Property

Friend Property Get Align() As Long
    Align = mNow.Align
End Property

Friend Property Let Align(ByVal NewAlign As Long)
    mNow.Align = NewAlign
End Property

Friend Property Get Rop() As Long
    Rop = mNow.Rop
End Property

Friend Property Let Rop(ByVal NewRop As Long)
    mNow.Rop = NewRop
    mTileReady = False
End Property

Friend Property Get Stretch() As Long
    Stretch = mNow.Stretch
End Property

Friend Property Let Stretch(ByVal NewMode As Long)
    mNow.Stretch = NewMode
End Property

Friend Property Get FillMode() As Long
    FillMode = mNow.Fill
End Property

Friend Property Let FillMode(ByVal NewMode As Long)
    mNow.Fill = NewMode
End Property

Friend Sub BrushOrigin(ByVal X As Long, ByVal Y As Long)
    mNow.BrushX = X: mNow.BrushY = Y
End Sub

Friend Function Save() As Long
    If mDeep = 0 Then
        ReDim mSaved(0 To 3)
    ElseIf mDeep > UBound(mSaved) Then
        ReDim Preserve mSaved(0 To mDeep * 2)
    End If
    mSaved(mDeep) = mNow
    mDeep = mDeep + 1
    Save = mDeep
End Function

' N: the number Save gave, or less than 0: so many back.
Friend Function Restore(ByVal N As Long) As Boolean
    Dim blank As DcState, i As Long
    If N < 0 Then N = mDeep + N + 1
    If N < 1 Or N > mDeep Then Exit Function
    mNow = mSaved(N - 1)
    For i = N - 1 To mDeep - 1: mSaved(i) = blank: Next
    mDeep = N - 1
    mTileReady = False
    If mWindow Or mNow.Map Is Nothing Then
        Reclip
    Else
        UseBitmap mNow.Map
    End If
    Restore = True
End Function

' ---------------------------------------------------------------- coordinates

Friend Property Get MapMode() As Long
    MapMode = IIf(mNow.World, 8, mNow.MapMode)
End Property

Friend Property Let MapMode(ByVal NewMode As Long)
    Dim w As Long, h As Long, unit As Long
    mNow.MapMode = NewMode
    Select Case NewMode
    Case 1
        mNow.WinW = 1: mNow.WinH = 1: mNow.ViewW = 1: mNow.ViewH = 1
    Case 2 To 7                                   ' LOMETRIC, HIMETRIC, LOENGLISH, HIENGLISH, TWIPS, ISOTROPIC
        w = ScreenCaps(4): h = ScreenCaps(6)
        Select Case NewMode
        Case 2, 7: mNow.WinW = w * 10: mNow.WinH = h * 10
        Case 3: mNow.WinW = w * 100: mNow.WinH = h * 100
        Case Else
            unit = 100
            If NewMode = 5 Then unit = 1000
            If NewMode = 6 Then unit = 1440
            mNow.WinW = Int(w * CDbl(unit) / 25.4 + 0.5): mNow.WinH = Int(h * CDbl(unit) / 25.4 + 0.5)
        End Select
        mNow.ViewW = ScreenCaps(8): mNow.ViewH = -ScreenCaps(10)
    End Select
End Property

Friend Sub WindowOrigin(ByRef X As Long, ByRef Y As Long)
    Dim t As Long
    t = mNow.WinX: mNow.WinX = X: X = t
    t = mNow.WinY: mNow.WinY = Y: Y = t
End Sub

Friend Sub ViewOrigin(ByRef X As Long, ByRef Y As Long)
    Dim t As Long
    t = mNow.ViewX: mNow.ViewX = X: X = t
    t = mNow.ViewY: mNow.ViewY = Y: Y = t
End Sub

' (Only MM_ISOTROPIC and MM_ANISOTROPIC have sizes that can be set.)
Friend Sub WindowSize(ByRef X As Long, ByRef Y As Long)
    Dim w As Long, h As Long
    w = mNow.WinW: h = mNow.WinH
    If mNow.MapMode >= 7 And X <> 0 And Y <> 0 Then mNow.WinW = X: mNow.WinH = Y: KeepShape
    X = w: Y = h
End Sub

Friend Sub ViewSize(ByRef X As Long, ByRef Y As Long)
    Dim w As Long, h As Long
    w = mNow.ViewW: h = mNow.ViewH
    If mNow.MapMode >= 7 And X <> 0 And Y <> 0 Then mNow.ViewW = X: mNow.ViewH = Y: KeepShape
    X = w: Y = h
End Sub

' MM_ISOTROPIC: a unit is as long across as down.
Private Sub KeepShape()
    Dim a As Double, b As Double
    If mNow.MapMode <> 7 Then Exit Sub
    a = Abs(CDbl(mNow.ViewW) / mNow.WinW): b = Abs(CDbl(mNow.ViewH) / mNow.WinH)
    If a > b Then
        mNow.ViewW = Sgn(mNow.ViewW) * Int(Abs(mNow.WinW) * b + 0.5)
    ElseIf b > a Then
        mNow.ViewH = Sgn(mNow.ViewH) * Int(Abs(mNow.WinH) * a + 0.5)
    End If
End Sub

' The program's coordinates as the device's: to the nearest sixteenth and then to the nearest pixel, as GDI does.
Friend Function ToX(ByVal X As LongLong) As Long
    If mNow.World Then
        X = ((Round16(X * mNow.M11) + Round16(mNow.DX) + 8) And -16) \ 16
    ElseIf mNow.WinW <> mNow.ViewW Then
        X = ((Scaled((X - mNow.WinX) * 16, mNow.ViewW, mNow.WinW) + 8) And -16) \ 16 + mNow.ViewX
    Else
        X = X - mNow.WinX + mNow.ViewX
    End If
    ToX = Held(X)
End Function

Friend Function ToY(ByVal Y As LongLong) As Long
    If mNow.World Then
        Y = ((Round16(Y * mNow.M22) + Round16(mNow.DY) + 8) And -16) \ 16
    ElseIf mNow.WinH <> mNow.ViewH Then
        Y = ((Scaled((Y - mNow.WinY) * 16, mNow.ViewH, mNow.WinH) + 8) And -16) \ 16 + mNow.ViewY
    Else
        Y = Y - mNow.WinY + mNow.ViewY
    End If
    ToY = Held(Y)
End Function

' A place in pixels as sixteenths of one.
Private Function Round16(ByVal V As Double) As LongLong
    If Abs(V) > 30000000 Then V = Sgn(V) * 30000000#
    Round16 = Int(V * 16 + 0.5)
End Function

' A point in sixteenths of a pixel.
Private Sub ToFine(ByVal X As Long, ByVal Y As Long, ByRef FX As Long, ByRef FY As Long)
    If mNow.World Then
        FX = Round16(X * mNow.M11 + Y * mNow.M21) + Round16(mNow.DX): FY = Round16(X * mNow.M12 + Y * mNow.M22) + Round16(mNow.DY)
    Else
        FX = ToX(X) * 16: FY = ToY(Y) * 16
    End If
End Sub

' The mapping of a metafile: M11, M12, M21, M22, DX, DY. Shapes other than lines and curves are not turned.
Friend Sub SetWorld(M() As Double)
    With mNow
        .World = True
        .M11 = CSng(M(0)): .M12 = CSng(M(1)): .M21 = CSng(M(2)): .M22 = CSng(M(3)): .DX = CSng(M(4)): .DY = CSng(M(5))
    End With
End Sub

' One unit is one pixel, from the corner on.
Friend Sub Plainly()
    With mNow
        .World = False: .MapMode = 1
        .WinX = 0: .WinY = 0: .WinW = 1: .WinH = 1: .ViewX = 0: .ViewY = 0: .ViewW = 1: .ViewH = 1
    End With
End Sub

' How many pixels a unit is, across and down.
Friend Sub Scales(ByRef W As Double, ByRef H As Double)
    If mNow.World Then
        W = Sqr(mNow.M11 * mNow.M11 + mNow.M12 * mNow.M12): H = Sqr(mNow.M21 * mNow.M21 + mNow.M22 * mNow.M22)
    Else
        W = Abs(mNow.ViewW / mNow.WinW): H = Abs(mNow.ViewH / mNow.WinH)
    End If
End Sub

' And in sixteenths of a pixel, not rounded: the angles of arcs and the sizes of round corners come from them.
Private Function ExactX(ByVal X As Double) As Double
    If mNow.World Then ExactX = (X * mNow.M11 + mNow.DX) * 16 Else ExactX = ((X - mNow.WinX) * mNow.ViewW / mNow.WinW + mNow.ViewX) * 16
End Function

Private Function ExactY(ByVal Y As Double) As Double
    If mNow.World Then ExactY = (Y * mNow.M22 + mNow.DY) * 16 Else ExactY = ((Y - mNow.WinY) * mNow.ViewH / mNow.WinH + mNow.ViewY) * 16
End Function

Private Sub ExactBox(ByVal X1 As Double, ByVal Y1 As Double, ByVal X2 As Double, ByVal Y2 As Double, E() As Double)
    Dim i As Long, t As Double
    E(0) = ExactX(X1): E(1) = ExactY(Y1): E(2) = ExactX(X2): E(3) = ExactY(Y2)
    For i = 0 To 1
        If E(i) > E(i + 2) Then t = E(i): E(i) = E(i + 2): E(i + 2) = t
    Next
End Sub

' V * Num / Den to the nearest, halves up.
Private Function Scaled(ByVal V As LongLong, ByVal Num As LongLong, ByVal Den As LongLong) As LongLong
    If Den < 0 Then Den = -Den: Num = -Num
    V = 2 * V * Num + Den
    Den = 2 * Den
    Scaled = V \ Den
    If V < 0 Then If Scaled * Den <> V Then Scaled = Scaled - 1
End Function

' Far away is as good as very far away.
Private Function Held(ByVal V As LongLong) As Long
    If V > 30000000 Then V = 30000000
    If V < -30000000 Then V = -30000000
    Held = V
End Function

' ---------------------------------------------------------------- clipping

' The clipping region becomes R (Mode 5), or itself put together with R as CombineRgn does. R Nothing: no clipping. Gives the kind of the result.
Friend Function ClipTo(ByVal R As GdiRegion, ByVal Mode As Long) As Long
    Dim n As GdiRegion, all As GdiRegion
    If R Is Nothing Then
        Set mNow.Clip = Nothing
        ClipTo = 2
    Else
        Set n = New GdiRegion
        Set all = mNow.Clip
        If all Is Nothing And Mode <> 5 Then
            Set all = New GdiRegion
            all.TakeBox -100000000, -100000000, 100000000, 100000000
        End If
        If Mode = 5 Then ClipTo = n.Combine(R, Nothing, 5) Else ClipTo = n.Combine(all, R, Mode)
        Set mNow.Clip = n
    End If
    Reclip
End Function

Friend Function ClipBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Mode As Long) As Long
    Dim b As GdiRegion
    X1 = ToX(X1): Y1 = ToY(Y1): X2 = ToX(X2): Y2 = ToY(Y2)
    InOrder X1, X2
    InOrder Y1, Y2
    Set b = New GdiRegion
    b.TakeBox X1, Y1, X2, Y2
    ClipBox = ClipTo(b, Mode)
End Function

Private Sub InOrder(ByRef A As Long, ByRef B As Long)
    Dim t As Long
    If A > B Then t = A: A = B: B = t
End Sub

' ---------------------------------------------------------------- the ink

' A color of the program as a word of the bitmap.
Private Function WordFor(ByVal Color As Long) As Long
    Color = Swapped(Color)
    If mDepth = 32 Then WordFor = Color Else WordFor = mNow.Map.WordOf(Color)
End Function

' What a pixel becomes with an ink P in ROP2 mode Rop.
Private Sub Mixture(ByVal P As Long, ByVal Rop As Long, ByRef A As Long, ByRef X As Long)
    Dim one As Long
    Rop = Rop - 1
    X = (P And -((Rop \ 4) And 1)) Or (Not P And -(Rop And 1))                      ' of a pixel whose bits are 0
    one = (P And -((Rop \ 8) And 1)) Or (Not P And -((Rop \ 2) And 1))              ' and 1
    A = X Xor one
End Sub

Private Sub InkColor(ByVal Color As Long)
    mTiled = False
    Mixture WordFor(Color), mNow.Rop, mAnd, mXor
End Sub

' The brush. False: there is nothing to draw.
Private Function InkBrush() As Boolean
    Dim b As GdiBrush
    Set b = mNow.Brush
    Select Case b.Style
    Case 0
        InkColor b.Color
    Case 1
        Exit Function
    Case Else
        mTiled = True
        If Not mTileReady Then
            MakeTile b
            mTileReady = True
        End If
    End Select
    InkBrush = True
End Function

' The same for boxes: without looking at the brush where the drawing mode does not use it.
Private Function BoxBrush() As Boolean
    BoxBrush = InkBrush()
    If mTiled And (mNow.Rop = 1 Or mNow.Rop = 6 Or mNow.Rop = 16) Then InkColor 0
End Function

Private Sub TileSize(ByVal W As Long, ByVal H As Long)
    mTileW = W: mTileH = H
    If W * CLngLng(H) * 8 > mTileRoom Then
        If mTile <> 0 Then MemFree mTile
        mTileRoom = W * CLngLng(H) * 8
        mTile = MemAlloc(mTileRoom)
    End If
End Sub

' The brush's pixels as And and Xor.
Private Sub MakeTile(ByVal B As GdiBrush)
    Dim x As Long, y As Long, p As LongLong, a As Long, e As Long, bits As Long, a2 As Long, e2 As Long, w As LongLong, m As GdiBitmap, n As Long
    If B.Style = 2 Then
        n = 8 * mGrain
        TileSize n, n
        Mixture WordFor(B.Color), mNow.Rop, a, e
        a2 = -1                                            ' between the lines: as it was, or the background color
        If mNow.Mode <> 1 Then Mixture WordFor(mNow.Back), mNow.Rop, a2, e2
        For y = 0 To n - 1
            bits = B.HatchRow(y \ mGrain)
            For x = 0 To n - 1
                p = mTile + (y * n + x) * 8^
                If (bits And ShiftRight(128, x \ mGrain)) <> 0 Then
                    MemLong(p) = a: MemLong(p + 4) = e
                Else
                    MemLong(p) = a2: MemLong(p + 4) = e2
                End If
            Next
        Next
        Exit Sub
    End If
    Set m = B.Map
    TileSize m.Wide, m.High
    w = MemAlloc(m.Wide * 4^)
    For y = 0 To m.High - 1
        PatternRow m, y, w
        For x = 0 To m.Wide - 1
            Mixture MemLong(w + x * 4), mNow.Rop, a, e
            p = mTile + (y * CLngLng(m.Wide) + x) * 8
            MemLong(p) = a: MemLong(p + 4) = e
        Next
    Next
    MemFree w
End Sub

' A row of a pattern's bitmap at P, as words of the bitmap that is drawn on.
Private Sub PatternRow(ByVal M As GdiBitmap, ByVal Y As Long, ByVal P As LongLong)
    M.ReadWords 0, Y, M.Wide, P
    Translate M, mNow.Map, P, M.Wide, mNow.Fore, mNow.Back, -1
End Sub

' N words of bitmap A at P become words of B. Fore and Back: the colors of a plain bitmap of 1 bit. One: the color that becomes 1 in one (else 0), or -1:
' white does.
Private Sub Translate(ByVal A As GdiBitmap, ByVal B As GdiBitmap, ByVal P As LongLong, ByVal N As Long, ByVal Fore As Long, ByVal Back As Long, _
    ByVal One As Long)
    Dim i As LongLong, c As Long, last As Long, was As Long, colorful As Boolean
    If A.Depth = 32 And (B.Depth = 32 Or B.Depth = 24) Then Exit Sub
    If A.Plain And B.Plain Then Exit Sub
    Fore = Swapped(Fore): Back = Swapped(Back)
    If One >= 0 Then One = Swapped(One)
    was = MemLong(P) Xor 1
    For i = P To P + (N - 1) * 4^ Step 4
        If MemLong(i) <> was Then                          ' (often the same as the one before)
            was = MemLong(i)
            c = A.ColorOf(was, Fore, Back)
            If B.Plain And One >= 0 Then last = (c = One) Else last = B.WordOf(c)
        End If
        MemLong(i) = last
    Next
End Sub

' ---------------------------------------------------------------- boxes and rows of ink, in the bitmap's coordinates

' A box, within the clipping.
Private Sub InkBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim a As LongLong, i As Long, l As Long, t As Long, r As Long, b As Long
    If X1 < mL Then X1 = mL
    If Y1 < mT Then Y1 = mT
    If X2 > mR Then X2 = mR
    If Y2 > mB Then Y2 = mB
    If X1 >= X2 Or Y1 >= Y2 Then Exit Sub
    If mClip.Count = 1 Then RawBox X1, Y1, X2, Y2: mNow.Map.Touch X1, Y1, X2, Y2: Exit Sub
    For i = 0 To mClip.Count - 1
        a = mClip.At + i * 16^
        t = MemLong(a + 4)
        If t >= Y2 Then Exit For
        l = MemLong(a): r = MemLong(a + 8): b = MemLong(a + 12)
        If l < X1 Then l = X1
        If t < Y1 Then t = Y1
        If r > X2 Then r = X2
        If b > Y2 Then b = Y2
        If l < r And t < b Then RawBox l, t, r, b
    Next
    mNow.Map.Touch X1, Y1, X2, Y2
End Sub

Private Sub RawBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim p As LongLong, first As LongLong, row As LongLong, y As Long, n As LongLong, stride As LongLong
    If mDepth <> 32 Then DeepBox X1, Y1, X2, Y2: Exit Sub
    n = X2 - X1
    stride = mNow.Map.Stride
    row = mNow.Map.Row(Y1) + X1 * 4^
    If mTiled Then
        For y = Y1 To Y2 - 1
            TileRow row, row + n * 4, X1, y
            row = row + stride
        Next
    ElseIf mAnd = 0 Then
        first = row
        For p = row To row + (n - 1) * 4 Step 4: MemLong(p) = mXor: Next
        For y = Y1 + 1 To Y2 - 1
            row = row + stride
            If n > 32 Then
                MemCopy row, first, n * 4
            Else
                For p = row To row + (n - 1) * 4 Step 4: MemLong(p) = mXor: Next
            End If
        Next
    Else
        For y = Y1 To Y2 - 1
            PlainRow row, row + n * 4
            row = row + stride
        Next
    End If
End Sub

' The same for a bitmap that has not 32 bits.
Private Sub DeepBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim y As Long, n As LongLong, few(0 To 63) As Long, words As LongLong
    n = X2 - X1
    words = VarPtr(few(0))
    If n > 64 Then words = MemAlloc(n * 4)
    For y = Y1 To Y2 - 1
        If mTiled Or mAnd <> 0 Then mNow.Map.ReadWords X1, y, n, words
        If mTiled Then TileRow words, words + n * 4, X1, y Else PlainRow words, words + n * 4
        mNow.Map.WriteWords X1, y, n, words
    Next
    If n > 64 Then MemFree words
End Sub

Private Sub PlainRow(ByVal P As LongLong, ByVal Ends As LongLong)
    Dim a As Long, x As Long
    a = mAnd: x = mXor
    Do While P < Ends
        MemLong(P) = (MemLong(P) And a) Xor x
        P = P + 4
    Loop
End Sub

' The tile's place at a pixel: patterns start at the corner of the window (or where the brush's origin is).
Private Function TileX(ByVal X As Long) As Long
    X = (X - mOrgX - mNow.BrushX) Mod mTileW
    If X < 0 Then X = X + mTileW
    TileX = X
End Function

Private Function TileY(ByVal Y As Long) As Long
    Y = (Y - mOrgY - mNow.BrushY) Mod mTileH
    If Y < 0 Then Y = Y + mTileH
    TileY = Y
End Function

Private Sub TileRow(ByVal P As LongLong, ByVal Ends As LongLong, ByVal X As Long, ByVal Y As Long)
    Dim t As LongLong, first As LongLong, last As LongLong
    first = mTile + TileY(Y) * CLngLng(mTileW) * 8
    last = first + mTileW * 8^
    t = first + TileX(X) * 8^
    Do While P < Ends
        MemLong(P) = (MemLong(P) And MemLong(t)) Xor MemLong(t + 4)
        P = P + 4: t = t + 8
        If t = last Then t = first
    Loop
End Sub

' A row of pixels of a shape (GdiPaths), in the device's coordinates.
Friend Sub Span(ByVal X1 As Long, ByVal X2 As Long, ByVal Y As Long)
    Dim a As LongLong, i As Long, l As Long, r As Long
    X1 = X1 + mOrgX: X2 = X2 + mOrgX: Y = Y + mOrgY
    If X1 < mL Then X1 = mL
    If X2 > mR Then X2 = mR
    If X1 >= X2 Or Y < mT Or Y >= mB Then Exit Sub
    If mGather Then RectsAdd mStroke, X1, Y, X2, Y + 1: Exit Sub
    If mClip.Count = 1 Then RawBox X1, Y, X2, Y + 1: Exit Sub
    For i = 0 To mClip.Count - 1
        a = mClip.At + i * 16^
        If MemLong(a + 4) > Y Then Exit For
        If MemLong(a + 12) > Y Then
            l = MemLong(a): r = MemLong(a + 8)
            If l < X1 Then l = X1
            If r > X2 Then r = X2
            If l < r Then RawBox l, Y, r, Y + 1
        End If
    Next
End Sub

' The lines that can be seen, in the device's coordinates.
Friend Sub SeenLines(ByRef Y1 As Long, ByRef Y2 As Long)
    Y1 = mT - mOrgY: Y2 = mB - mOrgY
End Sub

' A box of the bitmap was drawn on (in the device's coordinates).
Private Sub Mark(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    X1 = X1 + mOrgX: X2 = X2 + mOrgX: Y1 = Y1 + mOrgY: Y2 = Y2 + mOrgY
    If X1 < mL Then X1 = mL
    If Y1 < mT Then Y1 = mT
    If X2 > mR Then X2 = mR
    If Y2 > mB Then Y2 = mB
    If X1 < X2 And Y1 < Y2 Then mNow.Map.Touch X1, Y1, X2, Y2
End Sub

' ---------------------------------------------------------------- lines

' From a point to another, in sixteenths of a pixel; the last pixel is not drawn. A pixel belongs to a line that leaves the diamond around its middle.
Private Sub ThinLine(ByVal X1 As LongLong, ByVal Y1 As LongLong, ByVal X2 As LongLong, ByVal Y2 As LongLong)
    Dim steep As Boolean, dm As LongLong, dn As LongLong, first As LongLong, last As LongLong, t As LongLong, back As Boolean, i As Long, slope As Long
    X1 = X1 + mOrgX * 16^: X2 = X2 + mOrgX * 16^: Y1 = Y1 + mOrgY * 16^: Y2 = Y2 + mOrgY * 16^
    steep = Abs(Y2 - Y1) > Abs(X2 - X1)
    If steep Then t = X1: X1 = Y1: Y1 = t: t = X2: X2 = Y2: Y2 = t
    ' (now X is the coordinate that changes most; it is made to grow)
    back = X2 < X1
    If back Then X1 = -X1: X2 = -X2
    dm = X2 - X1: dn = Y2 - Y1
    If dm = 0 Then Exit Sub
    ' a line that runs exactly between two diagonals of pixels has a slope here, others 0
    If Abs(dn) = dm Then If ((Y1 - X1 * Sgn(dn)) And 15) = 8 Then slope = Sgn(dn)
    first = FirstCell(X1, Y1, back, slope)
    last = FirstCell(X2, Y2, back, slope) - 1
    If first > last Then Exit Sub
    For i = 0 To mClip.Count - 1
        LinePart mClip.At + i * 16^, first, last, X1, Y1, dm, dn, steep, back
    Next
    mPhase = mPhase + last - first + 1
End Sub

' The first column whose pixel is drawn by a line that starts at M, N: this one when the point is in the diamond around the middle of its pixel
' (of its edge only the right and the lower corner belong to it, but for a line along the edges the whole edge).
Private Function FirstCell(ByVal M As LongLong, ByVal N As LongLong, ByVal Back As Boolean, ByVal Slope As Long) As LongLong
    Dim c As LongLong, off As LongLong
    c = Floor16(M)
    M = M - c * 16
    If Slope <> 0 Then
        off = M + Abs(N - Floor16(N - M * Slope) * 16)
    Else
        off = M + Abs(N - Floor16(N + 8) * 16)
        If off = 8 And (M <> 8 Or Back) Then off = 9
        If M = 0 Then off = 0
    End If
    If off <= 8 Then FirstCell = c Else FirstCell = c + 1
End Function

Private Function Floor16(ByVal V As LongLong) As LongLong
    Floor16 = (V And -16) \ 16
End Function

' The part of a line inside the RECT at R.
Private Sub LinePart(ByVal R As LongLong, ByVal First As LongLong, ByVal Last As LongLong, ByVal M As LongLong, ByVal N As LongLong, _
    ByVal Dm As LongLong, ByVal Dn As LongLong, ByVal Steep As Boolean, ByVal Back As Boolean)
    Dim lowM As LongLong, highM As LongLong, lowN As LongLong, highN As LongLong, den As LongLong, num As LongLong, row As LongLong, c As LongLong
    Dim p As LongLong, stepM As LongLong, stepN As LongLong, start As LongLong, map As GdiBitmap, phase As LongLong
    start = First
    If Steep Then
        lowM = MemLong(R + 4): highM = MemLong(R + 12) - 1: lowN = MemLong(R): highN = MemLong(R + 8) - 1
    Else
        lowM = MemLong(R): highM = MemLong(R + 8) - 1: lowN = MemLong(R + 4): highN = MemLong(R + 12) - 1
    End If
    If Back Then c = lowM: lowM = -highM: highM = -c
    If First < lowM Then First = lowM
    If Last > highM Then Last = highM
    If First > Last Then Exit Sub
    ' the row at a column: the nearest, halves to the lower number
    den = 16 * Dm
    num = N * Dm + (16 * First - M) * Dn + 8 * Dm - 1
    row = num \ den
    If num < 0 Then If row * den <> num Then row = row - 1
    num = num - row * den
    Dn = Dn * 16
    phase = mPhase + First - start
    Set map = mNow.Map
    If mDepth = 32 And mDash = 0 Then
        stepN = map.Stride: stepM = 4
        If Steep Then c = stepN: stepN = stepM: stepM = c
        p = map.Row(0) + IIf(Back, -First, First) * stepM + row * stepN
        If Back Then stepM = -stepM
        For c = First To Last
            If row >= lowN Then If row <= highN Then MemLong(p) = (MemLong(p) And mAnd) Xor mXor
            p = p + stepM
            num = num + Dn
            If num >= den Then
                num = num - den: row = row + 1: p = p + stepN
                If Dn > 0 And row > highN Then Exit Sub
            ElseIf num < 0 Then
                num = num + den: row = row - 1: p = p - stepN
                If row < lowN Then Exit Sub
            End If
        Next
        Exit Sub
    End If
    For c = First To Last
        If row >= lowN And row <= highN Then
            If Steep Then Dot row, IIf(Back, -c, c), phase Else Dot IIf(Back, -c, c), row, phase
        End If
        phase = phase + 1
        num = num + Dn
        If num >= den Then
            num = num - den: row = row + 1
        ElseIf num < 0 Then
            num = num + den: row = row - 1
        End If
    Next
End Sub

Private Sub Dot(ByVal X As Long, ByVal Y As Long, ByVal Phase As LongLong)
    Dim v As Long, a As Long, e As Long
    a = mAnd: e = mXor
    If mDash <> 0 Then If ((mDash \ ShiftLeft(1, Phase \ (3 * mGrain) And 7)) And 1) = 0 Then a = mGapAnd: e = mGapXor
    mNow.Map.ReadWords X, Y, 1, VarPtr(v)
    v = (v And a) Xor e
    mNow.Map.WriteWords X, Y, 1, VarPtr(v)
End Sub

' The pen for thin lines. False: there is nothing to draw.
Private Function InkPen() As Boolean
    Dim s As Long
    s = mNow.Pen.Style
    If s = 5 Then Exit Function                            ' PS_NULL
    InkColor mNow.Pen.Color
    mDash = 0
    If s >= 1 And s <= 4 Then
        mDash = Choose(s, 63, 85, 39, 87)
        mGapAnd = -1: mGapXor = 0
        If mNow.Mode <> 1 Then Mixture WordFor(mNow.Back), mNow.Rop, mGapAnd, mGapXor
    End If
    InkPen = True
End Function

' How wide the pen is across, in sixteenths of a pixel; 0 for lines of one pixel.
Private Function PenWide() As Long
    PenSize PenWide, 0
End Function

' And down. (Less than one and a half pixels across is a line of one pixel, however high; in a metafile it must not be higher either.)
Private Sub PenSize(ByRef Wide As Long, ByRef High As Long)
    Dim w As Double, h As Double
    Scales w, h
    w = mNow.Pen.Wide * 16# * w: h = mNow.Pen.Wide * 16# * h
    Wide = PenUnits(w, w = h): High = PenUnits(h, w = h)
    If mNow.Pen.Edged Then
        If Wide < 16 Then Wide = 16                        ' (these are never made a line of one pixel)
        If High < 16 Then High = 16
    ElseIf w < 23.5 And Not (mNow.World And h >= 23.5) Then
        Wide = 0: High = 0
    End If
End Sub

Friend Sub MoveTo(ByRef X As Long, ByRef Y As Long)
    Dim oldX As Long, oldY As Long
    oldX = mNow.X: oldY = mNow.Y
    mNow.X = X: mNow.Y = Y
    X = oldX: Y = oldY
    mPhase = 0
    mOpen = False
End Sub

Friend Sub LineTo(ByVal X As Long, ByVal Y As Long)
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long
    If mMaking Then PathTo X, Y: Exit Sub
    ToFine mNow.X, mNow.Y, x1, y1
    ToFine X, Y, x2, y2
    mNow.X = X: mNow.Y = Y
    If mNow.Map Is Nothing Then Exit Sub
    If PenWide() > 0 Then
        Dim p As GdiPath
        PathAdd p, x1, y1, P_START
        PathAdd p, x2, y2, P_LINE
        Stroke p
        PathFree p
    ElseIf InkPen() Then
        ThinLine x1, y1, x2, y2
        x1 = (x1 And -16) \ 16: y1 = (y1 And -16) \ 16: x2 = (x2 And -16) \ 16 + 1: y2 = (y2 And -16) \ 16 + 1
        Mark IIf(x1 < x2, x1, x2), IIf(y1 < y2, y1, y2), IIf(x1 > x2, x1, x2) + 1, IIf(y1 > y2, y1, y2) + 1
    End If
End Sub

' Draws the lines of a path with the pen.
Private Sub Stroke(P As GdiPath)
    Dim wide As Long, high As Long, a As LongLong, ends As LongLong, x As Long, y As Long, x0 As Long, y0 As Long, kind As Long
    Dim box(0 To 3) As Long, area As GdiPath
    If Not InkPen() Then Exit Sub
    PenSize wide, high
    If wide > 0 Then
        Widen P, area, wide, high
        FillInk area, 2
        PathFree area
        Exit Sub
    End If
    ends = P.At + P.Count * P_SIZE
    For a = P.At To ends - P_SIZE Step P_SIZE
        kind = MemLong(a + 8)
        If (kind And P_START) <> 0 Then
            x0 = MemLong(a): y0 = MemLong(a + 4)
            If Not mOnward Then mPhase = 0
        Else
            ThinLine x, y, MemLong(a), MemLong(a + 4)
        End If
        x = MemLong(a): y = MemLong(a + 4)
        If (kind And P_CLOSE) <> 0 Then ThinLine x, y, x0, y0
    Next
    PathBox P, box
    Mark box(0), box(1), box(2), box(3)
End Sub

Private Sub Widen(P As GdiPath, Area As GdiPath, ByVal Wide As Long, ByVal High As Long)
    With mNow.Pen
        If .Edged Then PathEdged P, Area, Wide, High, .Ends, .Joins Else PathWiden P, Area, Wide, High
    End With
End Sub

' Fills a path with the ink of now.
Private Sub FillInk(P As GdiPath, ByVal Mode As Long)
    Dim box(0 To 3) As Long
    PathFill P, Me, Mode
    PathBox P, box
    Mark box(0), box(1), box(2), box(3)
End Sub

' Fills a path but for what its lines will cover, so that no pixel is mixed twice.
Private Sub FillInside(P As GdiPath)
    Dim area As GdiPath, all As GdiRects, inside As GdiRects, wide As Long, high As Long
    PenSize wide, high
    Widen P, area, wide, high
    mGather = True
    PathFill area, Me, 2
    mGather = False
    PathFree area
    all = mClip
    RectsCombine inside, all, mStroke, 4
    RectsFree mStroke
    mClip = inside
    FindBox
    FillInk P, mNow.Fill
    RectsFree mClip
    mClip = all
    FindBox
End Sub

' Draws a path: filled with the brush, its lines with the pen.
Friend Sub DrawPath(P As GdiPath, ByVal Filled As Boolean)
    If mNow.Map Is Nothing Or P.Count = 0 Then Exit Sub
    If mSolid Then
        If InkPen() Then FillInk P, 1
        Exit Sub
    End If
    If Filled Then
        If InkBrush() Then
            If PenWide() > 0 And mNow.Pen.Style <> 5 And mNow.Rop <> 13 Then
                FillInside P
            Else
                FillInk P, mNow.Fill
                PathStraight P
            End If
        End If
    End If
    Stroke P
End Sub

' ---------------------------------------------------------------- shapes

' The box of a shape in sixteenths of a pixel: O all of it, B the line in the middle of the pen, right and below through the last pixels. Without a pen
' it is a little smaller, a wide pen of PS_INSIDEFRAME has room inside. One that is wider than the box makes all of it solid (mSolid). False: there is none.
Private Function ShapeBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, B() As Long, O() As Long) As Boolean
    Dim i As Long, inset(0 To 1) As Long, less As Long, w As Long, h As Long
    ToFine X1, Y1, X1, Y1
    ToFine X2, Y2, X2, Y2
    InOrder X1, X2
    InOrder Y1, Y2
    If (X1 = X2 Or Y1 = Y2) And Not mNow.World Then Exit Function
    O(0) = X1: O(1) = Y1: O(2) = X2: O(3) = Y2
    mSolid = False
    If Not mNow.World Then less = 16                       ' (metafiles have the last pixels, not the ones behind them)
    PenSize w, h
    If mNow.Pen.Style = 5 Then
        If less > 0 Or X1 = X2 Or Y1 = Y2 Then inset(0) = -4: inset(1) = -4: less = less * 2
    ElseIf mNow.Pen.Style = 6 And w > 0 Then
        less = 0
        mSolid = w > O(2) - O(0) Or h > O(3) - O(1)
        If Not mSolid Then inset(0) = w \ 2: inset(1) = h \ 2
    End If
    For i = 0 To 1
        B(i) = O(i) + inset(i): B(i + 2) = O(i + 2) - inset(i) - less
    Next
    ShapeBox = True
End Function

Friend Sub Rectangle(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim b(0 To 3) As Long, w As Long, x As Long, y As Long, r As Long, d As Long, p As GdiPath, i As Long, o(0 To 3) As Long, grow As Long
    Dim half(0 To 1) As Long, h As Long
    If mMaking Then Shape 5, X1, Y1, X2, Y2, 0, 0, 0, 0: Exit Sub
    If mNow.Map Is Nothing Or Not ShapeBox(X1, Y1, X2, Y2, b, o) Then Exit Sub
    PenSize w, h
    If mNow.World And w = 0 Then
        For i = 0 To 3
            o(i) = Up16(o(i)) * 16
            If mNow.Pen.Style <> 5 Then b(i) = o(i)
        Next
        If mNow.Pen.Style = 5 Then o(2) = o(2) + 16: o(3) = o(3) + 16
    End If
    If mNow.Pen.Style = 5 Then
        If BoxBrush() Then InkBox o(0) \ 16 + mOrgX, o(1) \ 16 + mOrgY, o(2) \ 16 - 1 + mOrgX, o(3) \ 16 - 1 + mOrgY
        Exit Sub
    End If
    If w > 0 Then
        ' the lines are a frame with sharp corners, the brush fills what is inside
        If b(0) = b(2) And b(1) = b(3) And Not mSolid Then
            PathAdd p, b(0), b(1), P_START Or P_CLOSE         ' (a dot)
            Stroke p
            PathFree p
            Exit Sub
        End If
        If mSolid Then w = 0: h = 0
        For i = 0 To 1
            half(i) = PenEdge(IIf(i = 0, w, h), i = 0): grow = half(i)       ' (what is one pixel high is a line without its ends)
            If b(1 - i) = b(3 - i) Then grow = 0
            o(i) = b(i) - grow: o(i + 2) = b(i + 2) + grow
        Next
        For i = 0 To 1
            b(i) = b(i) + half(i): b(i + 2) = b(i + 2) - half(i)
        Next
        For i = 0 To 3
            o(i) = Up16(o(i)) + IIf((i And 1) = 0, mOrgX, mOrgY): b(i) = Up16(b(i)) + IIf((i And 1) = 0, mOrgX, mOrgY)
        Next
        If mSolid Or b(2) <= b(0) Or b(3) <= b(1) Then
            If InkPen() Then InkBox o(0), o(1), o(2), o(3)
            Exit Sub
        End If
        If InkBrush() Then InkBox b(0), b(1), b(2), b(3)
        If InkPen() Then FrameInk o, b
        Exit Sub
    End If
    x = b(0) \ 16: y = b(1) \ 16: r = b(2) \ 16: d = b(3) \ 16
    If BoxBrush() Then InkBox x + 1 + mOrgX, y + 1 + mOrgY, r + mOrgX, d + mOrgY
    If x < r And y < d And (mNow.Pen.Style = 0 Or mNow.Pen.Style = 6) Then
        InkPen
            o(0) = x + mOrgX: o(1) = y + mOrgY: o(2) = r + 1 + mOrgX: o(3) = d + 1 + mOrgY
            b(0) = o(0) + 1: b(1) = o(1) + 1: b(2) = o(2) - 1: b(3) = o(3) - 1
            FrameInk o, b
    Else
        PathFrame p, b
        Stroke p
        PathFree p
    End If
End Sub

Private Function Up16(ByVal V As Long) As Long
    Up16 = ((V + 15) And -16) \ 16
End Function

' What is in box O but not in I, in the bitmap's coordinates.
Private Sub FrameInk(O() As Long, I() As Long)
    InkBox O(0), O(1), O(2), I(1)
    InkBox O(0), I(1), I(0), I(3)
    InkBox I(2), I(1), O(2), I(3)
    InkBox O(0), I(3), O(2), O(3)
End Sub

Friend Sub Ellipse(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Shape 3, X1, Y1, X2, Y2, 0, 0, 0, 0
End Sub

Friend Sub RoundRect(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal W As Long, ByVal H As Long)
    If W = 0 Or H = 0 Then Rectangle X1, Y1, X2, Y2 Else Shape 4, X1, Y1, X2, Y2, W, H, 0, 0
End Sub

' How: 0 the line only (Arc), 1 with lines to the middle (Pie), 2 with a line between the ends (Chord).
Friend Sub Arc(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal X3 As Long, ByVal Y3 As Long, _
    ByVal X4 As Long, ByVal Y4 As Long, ByVal How As Long)
    Shape How, X1, Y1, X2, Y2, X3, Y3, X4, Y4
End Sub

' A shape as a path. Kind: 0 to 2 as Arc has them, 3 an ellipse, 4 a box with round corners of the size X3, Y3, 5 with sharp ones.
Friend Sub Shape(ByVal Kind As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal X3 As Long, ByVal Y3 As Long, _
    ByVal X4 As Long, ByVal Y4 As Long)
    Dim b(0 To 3) As Long, o(0 To 3) As Long, e(0 To 3) As Double, p As GdiPath, keep As DcState, w As Double, h As Double, q(0 To 7) As Long
    If Turned() And Kind = 5 And mNow.Pen.Style <> 6 Then
        q(0) = X2: q(1) = Y1: q(2) = X1: q(3) = Y1: q(4) = X1: q(5) = Y2: q(6) = X2: q(7) = Y2
        AddPoints p, VarPtr(q(0)), 4, True, False
        Show p, True
        PathFree p
        Exit Sub
    End If
    If Turned() Then                                       ' it is made upright and then turned
        keep = mNow
        Scales w, h
        mNow.M11 = w: mNow.M12 = 0: mNow.M21 = 0: mNow.M22 = h: mNow.DX = 0: mNow.DY = 0
    End If
    If ShapeBox(X1, Y1, X2, Y2, b, o) Then
        ExactBox X1, Y1, X2, Y2, e
        Select Case Kind
        Case 3: PathEllipse p, b
        Case 4: PathRound p, b, e, Abs(ExactX(X3) - ExactX(0)), Abs(ExactY(Y3) - ExactY(0))
        Case 5: PathFrame p, b
        Case Else: If Not mSolid And X1 <> X2 And Y1 <> Y2 Then PathArc p, b, e, ExactX(X3), ExactY(Y3), ExactX(X4), ExactY(Y4), Kind
        End Select
    End If
    If w <> 0 Then
        mNow = keep
        If w > 0 And h > 0 Then PathTurn p, mNow.M11 / w, mNow.M12 / w, mNow.M21 / h, mNow.M22 / h, mNow.DX * 16, mNow.DY * 16
    End If
    Show p, Kind <> 0
    PathFree p
End Sub

' A new path is drawn, or becomes a part of the one that is made.
Private Sub Show(P As GdiPath, ByVal Filled As Boolean)
    If P.Count = 0 Then Exit Sub
    If Not mMaking Then DrawPath P, Filled: Exit Sub
    PathJoin mPath, P, 0
    mOpen = False
End Sub

Private Function Turned() As Boolean
    Turned = mNow.World And (mNow.M12 <> 0 Or mNow.M21 <> 0)
End Function

' False: lines and boxes have to be drawn with PathTo and Shape.
Friend Property Get Straight() As Boolean
    Straight = Not (mMaking Or Turned())
End Property

' A line from the current position on.
Friend Sub PathTo(ByVal X As Long, ByVal Y As Long)
    Dim q(0 To 1) As Long
    q(0) = X: q(1) = Y
    Curves VarPtr(q(0)), 1, False, False, True
End Sub

' Count POINTs at At (Short: of two Integers) as lines, closed and filled or not.
Friend Sub Poly(ByVal At As LongLong, ByVal Count As Long, ByVal Closed As Boolean, ByVal Short As Boolean)
    Dim p As GdiPath
    mSolid = False
    AddPoints p, At, Count, Closed, Short
    Show p, Closed
    PathFree p
End Sub

Friend Sub AddPoints(P As GdiPath, ByVal At As LongLong, ByVal Count As Long, ByVal Closed As Boolean, ByVal Short As Boolean)
    Dim i As Long, x As Long, y As Long, kind As Long
    If Count < 2 Then Exit Sub
    For i = 0 To Count - 1
        PointAt At, i, Short, x, y
        kind = IIf(i = 0, P_START, P_LINE)
        If i = Count - 1 And Closed Then kind = kind Or P_CLOSE
        ToFine x, y, x, y
        PathAdd P, x, y, kind
    Next
End Sub

' N figures of lines, drawn as one: POINTs at At, how many each has at Counts (Longs).
Friend Sub Figures(ByVal At As LongLong, ByVal Counts As LongLong, ByVal N As Long, ByVal Closed As Boolean, ByVal Short As Boolean)
    Dim p As GdiPath, i As Long
    mSolid = False
    For i = 0 To N - 1
        AddPoints p, At, MemLong(Counts + i * 4^), Closed, Short
        At = At + MemLong(Counts + i * 4^) * IIf(Short, 4^, 8^)
    Next
    Show p, Closed
    PathFree p
End Sub

' Lines, or Bezier curves of three points each. From the current position on, which moves to their end (GoOn), or from the first point.
Friend Sub Curves(ByVal At As LongLong, ByVal Count As Long, ByVal Bent As Boolean, ByVal Short As Boolean, ByVal GoOn As Boolean)
    Dim p As GdiPath, i As Long, x As Long, y As Long, v(0 To 7) As Long, k As Long
    If GoOn Then
        ToFine mNow.X, mNow.Y, v(0), v(1)
    Else
        If Count < 2 Then Exit Sub
        PointAt At, 0, Short, x, y
        ToFine x, y, v(0), v(1)
        i = 1
    End If
    PathAdd p, v(0), v(1), P_START
    For i = i To Count - 1
        PointAt At, i, Short, x, y
        k = k + 1
        ToFine x, y, v(k * 2), v(k * 2 + 1)
        If Not Bent Then
            PathAdd p, v(2), v(3), P_LINE: k = 0
        ElseIf k = 3 Then
            PathCurve p, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
            v(0) = v(6): v(1) = v(7): k = 0
        End If
    Next
    If GoOn Then mNow.X = x: mNow.Y = y
    If Not GoOn Then
        Show p, False
    ElseIf mMaking Then
        GoOnPath p
    Else
        mOnward = True
        DrawPath p, False
        mOnward = False
    End If
    PathFree p
End Sub

Private Sub PointAt(ByVal At As LongLong, ByVal I As Long, ByVal Short As Boolean, ByRef X As Long, ByRef Y As Long)
    If Short Then
        X = MemInteger(At + I * 4^): Y = MemInteger(At + I * 4^ + 2)
    Else
        X = MemLong(At + I * 8^): Y = MemLong(At + I * 8^ + 4)
    End If
End Sub

' ---------------------------------------------------------------- paths

Friend Sub PathBegin()
    mMaking = True: mOpen = False
    mPath.Count = 0
End Sub

Friend Sub PathStop()
    mMaking = False
End Sub

' Lines that go on where the path ends, unless a new figure begins.
Private Sub GoOnPath(P As GdiPath)
    PathJoin mPath, P, IIf(mOpen, 1, 0)
    mOpen = True
End Sub

Friend Sub PathClose()
    If mOpen Then PathEnd mPath
    mOpen = False
End Sub

' What the path is for: 1 to fill it, 2 to draw its lines, 3 both, 4 to clip with it (Mode as CombineRgn). Then it is gone.
Friend Sub PathUse(ByVal How As Long, ByVal Mode As Long)
    Dim pen As GdiPen, r As GdiRegion, all As GdiRects, wide As GdiRects
    mMaking = False: mSolid = False
    If mPath.Count = 0 Then Exit Sub
    Select Case How
    Case 1
        Set pen = mNow.Pen
        Set mNow.Pen = StockPen(8)
        DrawPath mPath, True
        Set mNow.Pen = pen
    Case 4
        all = mClip                                        ' (rows that cannot be seen count too: a later mode may show them)
        RectsAdd wide, -30000, -30000, 30000, 30000
        mClip = wide
        FindBox
        mGather = True
        PathFill mPath, Me, mNow.Fill
        mGather = False
        RectsFree mClip
        mClip = all
        RectsMove mStroke, -mOrgX, -mOrgY
        Set r = New GdiRegion
        r.TakeRects mStroke
        RectsFree mStroke
        ClipTo r, Mode
    Case Else
        If How = 3 Then PathCloseAll mPath
        DrawPath mPath, How = 3
    End Select
    mPath.Count = 0
End Sub

' ---------------------------------------------------------------- boxes in the program's coordinates

' FillRect: with a brush, whatever the drawing mode is.
Friend Sub FillBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal B As GdiBrush)
    X1 = ToX(X1): Y1 = ToY(Y1): X2 = ToX(X2): Y2 = ToY(Y2)
    InOrder X1, X2
    InOrder Y1, Y2
    BrushBox X1, Y1, X2, Y2, B, 13
End Sub

Friend Sub BrushBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal B As GdiBrush, ByVal Rop As Long)
    Dim old As GdiBrush, r As Long, m As Long
    If mNow.Map Is Nothing Then Exit Sub
    r = mNow.Rop: m = mNow.Mode
    Set old = mNow.Brush
    If Not (old Is B And r = Rop And m = 2) Then mTileReady = False
    Set mNow.Brush = B
    mNow.Rop = Rop: mNow.Mode = 2                           ' (hatches are never transparent here)
    If InkBrush() Then InkBox X1 + mOrgX, Y1 + mOrgY, X2 + mOrgX, Y2 + mOrgY
    If Not (old Is B And r = Rop And m = 2) Then mTileReady = False
    Set mNow.Brush = old
    mNow.Rop = r: mNow.Mode = m
End Sub

Friend Sub FillColor(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    If mNow.Map Is Nothing Then Exit Sub
    mTiled = False
    mAnd = 0: mXor = WordFor(Color)
    AnyBox X1, Y1, X2, Y2
End Sub

Friend Function PixelAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim v As Long
    PixelAt = -1
    If mNow.Map Is Nothing Then Exit Function
    X = ToX(X) + mOrgX: Y = ToY(Y) + mOrgY
    If Not Seen(X, Y) Then Exit Function
    mNow.Map.ReadWords X, Y, 1, VarPtr(v)
    PixelAt = Swapped(mNow.Map.ColorOf(v, 0, &HFFFFFF))
End Function

Friend Sub SetPixel(ByVal X As Long, ByVal Y As Long, ByVal Color As Long)
    X = ToX(X): Y = ToY(Y)
    If mNow.Map Is Nothing Then Exit Sub
    InkColor Color
    InkBox X + mOrgX, Y + mOrgY, X + mOrgX + 1, Y + mOrgY + 1
End Sub

Private Function Seen(ByVal X As Long, ByVal Y As Long) As Boolean
    Dim a As LongLong
    For a = mClip.At To mClip.At + (mClip.Count - 1) * 16^ Step 16
        If X >= MemLong(a) And X < MemLong(a + 8) And Y >= MemLong(a + 4) And Y < MemLong(a + 12) Then Seen = True: Exit Function
    Next
End Function

' DrawFocusRect: a frame of the text color and the background color in turn, put on with Xor.
Friend Sub FocusFrame(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim k As Long
    If mNow.Map Is Nothing Then Exit Sub
    TileSize 2, 2
    For k = 0 To 3
        MemLong(mTile + k * 8) = -1: MemLong(mTile + k * 8 + 4) = WordFor(IIf(k = 1 Or k = 2, mNow.Back, mNow.Fore))
    Next
    mTiled = True: mTileReady = False
    AnyBox X1, Y1, X2, Y1 + 1
    AnyBox X1, Y2 - 1, X2, Y2
    AnyBox X1, Y1 + 1, X1 + 1, Y2 - 1
    AnyBox X2 - 1, Y1 + 1, X2, Y2 - 1
End Sub

' A box of ink in the program's coordinates.
Private Sub AnyBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    X1 = ToX(X1): Y1 = ToY(Y1): X2 = ToX(X2): Y2 = ToY(Y2)
    InOrder X1, X2
    InOrder Y1, Y2
    InkBox X1 + mOrgX, Y1 + mOrgY, X2 + mOrgX, Y2 + mOrgY
End Sub

' ---------------------------------------------------------------- copying

' The box in the device's coordinates that a corner and a size in the program's stand for; sizes below 0 stay so.
Friend Sub ToBox(ByRef X As Long, ByRef Y As Long, ByRef W As Long, ByRef H As Long)
    Dim x2 As Long, y2 As Long
    x2 = ToX(X + CLngLng(W)): y2 = ToY(Y + CLngLng(H))
    X = ToX(X): Y = ToY(Y)
    W = x2 - X: H = y2 - Y
End Sub

Friend Function UsesPattern(ByVal Rop As Long) As Boolean
    UsesPattern = ((Rop \ 16) And 15) <> (Rop And 15)
End Function

Friend Function UsesSource(ByVal Rop As Long) As Boolean
    UsesSource = ((Rop \ 4) And 51) <> (Rop And 51)
End Function

' BitBlt without a source.
Friend Sub PatternBox(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Rop As Long)
    ' (its bits with a pattern of 0 and of 1, as ROP2 has them)
    BrushBox IIf(W < 0, X + W, X), IIf(H < 0, Y + H, Y), IIf(W < 0, X, X + W), IIf(H < 0, Y, Y + H), _
        IIf(UsesPattern(Rop), mNow.Brush, StockBrush(0)), ((Rop And 3) Or ((Rop \ 4) And 12)) + 1
End Sub

' BitBlt and StretchBlt with a source: all in the device's coordinates. Rop: the operation's number for pattern, source and what is there (0 to 255).
' Dib: as StretchDIBits does it.
Friend Sub Blit(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Src As GdiDc, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long, ByVal SH As Long, ByVal Rop As Long, Optional ByVal Dib As Boolean)
    Dim b(0 To 3) As Long, s As GdiBitmap, c As BlitPlan, i As Long
    Set Src = Src.Shown(SX, SY, SW, SH)
    Set s = Src.Map
    If mNow.Map Is Nothing Or s Is Nothing Then Exit Sub
    If Not PlanAxes(c, X + mOrgX, Y + mOrgY, W, H, SX + Src.OrgX, SY + Src.OrgY, SW, SH, s, Dib) Then If c.Same Or c.X.Near Or Rop = 204 Then Exit Sub
    For i = 0 To 3: b(i) = c.Box(i): Next
    If Not (c.Same Or c.X.Near Or Rop = 204) Then
        ' (all is drawn then: pixels of 0 where the source has nothing)
        b(0) = Larger(c.X.D, mL): b(1) = Larger(c.Y.D, mT)
        b(2) = -Larger(-c.X.D - c.X.N, -mR): b(3) = -Larger(-c.Y.D - c.Y.N, -mB)
        If b(0) >= b(2) Or b(1) >= b(3) Then Exit Sub
    End If
    ' onto itself: from a copy, but for a plain move
    If s Is mNow.Map Then If Not c.Same Or Rop <> 204 Or mClip.Count > 1 Then Set s = s.Copy()
    Set c.S = s
    c.One = Src.Back
    c.Mode = mNow.Stretch
    If c.Mode < 1 Or c.Mode > 4 Then c.Mode = 1
    c.Rop = Rop
    If UsesPattern(Rop) Then
        If Not PlanPattern(c) Then Exit Sub
    Else
        PlanMasks c, 0
    End If
    If Not c.Same Then PlanColumns c
    BlitBox c, b
    mNow.Map.Touch b(0), b(1), b(2), b(3)
    If c.Tile <> 0 Then MemFree c.Tile
    If c.Cols <> 0 Then MemFree c.Cols
End Sub

' The two axes. False: no place has a pixel in the source.
Private Function PlanAxes(C As BlitPlan, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long, ByVal SH As Long, ByVal S As GdiBitmap, ByVal Dib As Boolean) As Boolean
    If W = 0 Or H = 0 Or SW = 0 Or SH = 0 Then Exit Function
    C.Same = W = SW And H = SH
    If C.Same Then
        If W < 0 Then X = X + W: SX = SX + W: W = -W: SW = W
        If H < 0 Then Y = Y + H: SY = SY + H: H = -H: SH = H
    End If
    C.X.Near = Not Dib And Abs(Abs(W) - Abs(SW)) <= 1 And Abs(Abs(H) - Abs(SH)) <= 1 And (W < 0) = (SW < 0) And (H < 0) = (SH < 0)
    C.Y.Near = C.X.Near
    PlanAxis C.X, X, W, SX, SW, S.Wide, mL, mR, C.Box(0), C.Box(2)
    PlanAxis C.Y, Y, H, SY, SH, S.High, mT, mB, C.Box(1), C.Box(3)
    PlanAxes = C.Box(0) < C.Box(2) And C.Box(1) < C.Box(3)
End Function

Private Function Larger(ByVal A As Long, ByVal B As Long) As Long
    If A > B Then Larger = A Else Larger = B
End Function

' From, Till: the places between Low and High that have pixels in the source; it has Size of them.
Private Sub PlanAxis(A As BlitAxis, ByVal D As Long, ByVal N As Long, ByVal S As Long, ByVal M As Long, ByVal Size As Long, ByVal Low As Long, _
    ByVal High As Long, _
    ByRef From As Long, ByRef Till As Long)
    A.Turned = (N < 0) <> (M < 0)
    If N < 0 Then D = D + N + 1: N = -N
    If M < 0 Then S = S + M + 1: M = -M
    A.D = D: A.N = N: A.S = S: A.M = M: A.Size = Size
    ' (what the source does not have is left out before it is turned: GDI's way)
    A.Flip = Larger(S, 0) - Larger(-S - M, -Size) - 1
    From = D: Till = D + N
    If From < Low Then From = Low
    If Till > High Then Till = High
    Do While From < Till
        If Inside(A, From) Then Exit Do
        From = From + 1
    Loop
    Do While From < Till
        If Inside(A, Till - 1) Then Exit Do
        Till = Till - 1
    Loop
End Sub

Private Function Inside(A As BlitAxis, ByVal P As Long) As Boolean
    Dim s As Long
    s = StraightAt(A, P)
    Inside = s >= 0 And s < A.Size
End Function

' The source's place for place P: the one in the middle. (Not turned yet.)
Private Function StraightAt(A As BlitAxis, ByVal P As Long) As Long
    P = P - A.D
    If A.Near Then
        If P >= A.M Then P = A.M - 1
    ElseIf A.M <> A.N Then
        P = ((2 * P + 1) * CLngLng(A.M)) \ (2 * CLngLng(A.N))
    End If
    StraightAt = A.S + P
End Function

' The places of the source that are joined at place P, First to Last (where many become few, all since the place before).
Private Sub JoinedAt(A As BlitAxis, ByVal P As Long, ByVal Mode As Long, ByRef First As Long, ByRef Last As Long)
    Dim t As Long
    Last = StraightAt(A, P)
    First = Last
    If A.M > A.N And Mode < 3 And Not A.Near Then
        If P = A.D Then First = A.S Else First = StraightAt(A, P - 1) + 1
        If First < 0 Then First = 0
    End If
    If A.Turned Then t = A.Flip - First: First = A.Flip - Last: Last = t
End Sub

Private Sub PlanColumns(C As BlitPlan)
    Dim x As Long, a As Long, b As Long, x1 As Long
    x1 = C.Box(0)
    If x1 >= C.Box(2) Then Exit Sub
    C.Cols = MemAlloc((C.Box(2) - x1) * 8^)
    For x = x1 To C.Box(2) - 1
        JoinedAt C.X, x, C.Mode, a, b
        MemLong(C.Cols + (x - x1) * 8^) = a
        MemLong(C.Cols + (x - x1) * 8^ + 4) = b
    Next
End Sub

' The operation with a pattern of P.
Private Sub PlanMasks(C As BlitPlan, ByVal P As Long)
    Dim a As Long, b As Long, s As Long, e As Long, r As Long
    r = C.Rop
    a = (P And -((r \ 16) And 1)) Or (Not P And -(r And 1))                 ' the result for S 0 and D 0
    b = (P And -((r \ 32) And 1)) Or (Not P And -((r \ 2) And 1))           ' 0 1
    s = (P And -((r \ 64) And 1)) Or (Not P And -((r \ 4) And 1))           ' 1 0
    e = (P And -((r \ 128) And 1)) Or (Not P And -((r \ 8) And 1))          ' 1 1
    C.K0 = a: C.K1 = a Xor b: C.K2 = a Xor s: C.K3 = a Xor b Xor s Xor e
End Sub

' The brush for an operation that uses it. False: it draws nothing.
Private Function PlanPattern(C As BlitPlan) As Boolean
    Dim b As GdiBrush, x As Long, y As Long, bits As Long, m As GdiBitmap, n As Long
    Set b = mNow.Brush
    Select Case b.Style
    Case 0
        PlanMasks C, WordFor(b.Color)
    Case 1
        Exit Function
    Case 2
        n = 8 * mGrain
        mTileW = n: mTileH = n
        C.Tile = MemAlloc(n * n * 4^)
        For y = 0 To n - 1
            bits = b.HatchRow(y \ mGrain)
            For x = 0 To n - 1
                MemLong(C.Tile + (y * n + x) * 4^) = WordFor(IIf((bits And ShiftRight(128, x \ mGrain)) <> 0, b.Color, mNow.Back))
            Next
        Next
    Case Else
        Set m = b.Map
        mTileW = m.Wide: mTileH = m.High
        C.Tile = MemAlloc(mTileW * CLngLng(mTileH) * 4)
        For y = 0 To mTileH - 1: PatternRow m, y, C.Tile + y * CLngLng(mTileW) * 4: Next
    End Select
    mTileReady = False                                       ' (the ink's own tile may have another size)
    PlanPattern = True
End Function

' Copies the box B (in the bitmap's coordinates) within the clipping.
Private Sub BlitBox(C As BlitPlan, B() As Long)
    Dim i As Long, a As LongLong, l As Long, t As Long, r As Long, d As Long, room As LongLong
    room = MemAlloc((B(2) - B(0) + C.S.Wide) * 8^)             ' rows of words: of the source, and of what is there; then all of the source
    For i = 0 To mClip.Count - 1
        a = mClip.At + i * 16^
        t = MemLong(a + 4)
        If t >= B(3) Then Exit For
        l = MemLong(a): r = MemLong(a + 8): d = MemLong(a + 12)
        If l < B(0) Then l = B(0)
        If t < B(1) Then t = B(1)
        If r > B(2) Then r = B(2)
        If d > B(3) Then d = B(3)
        If l < r And t < d Then BlitPart C, l, t, r, d, room, room + (B(2) - B(0)) * 4^
    Next
    MemFree room
End Sub

Private Sub BlitPart(C As BlitPlan, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Room As LongLong, _
    ByVal Room2 As LongLong)
    Dim y As Long, first As Long, last As Long, way As Long, g1 As Long, g2 As Long, s As LongLong, d As LongLong, n As LongLong
    Dim m As GdiBitmap, asIs As Boolean, plain As Boolean
    n = X2 - X1
    g1 = Larger(X1, C.Box(0)): g2 = -Larger(-X2, -C.Box(2))
    Set m = mNow.Map
    asIs = C.S.Depth = 32 And (mDepth = 32 Or mDepth = 24)
    plain = C.Rop = 204
    C.Early = plain And Not asIs And Not C.Same And C.Mode < 3
    first = Y1: last = Y2 - 1: way = 1
    If C.S Is m And C.Y.D > C.Y.S Then first = last: last = Y1: way = -1
    For y = first To last Step way
        If C.Same Then
            If asIs Then
                s = C.S.Row(y - C.Y.D + C.Y.S) + (X1 - C.X.D + C.X.S) * 4^
            Else
                s = Room
                C.S.ReadWords X1 - C.X.D + C.X.S, y - C.Y.D + C.Y.S, n, s
            End If
            If Not asIs Then Translate C.S, m, s, n, mNow.Fore, mNow.Back, C.One
        Else
            s = Room
            If n > g2 - g1 Or y < C.Box(1) Or y >= C.Box(3) Then MemZero s, n * 4
            If g1 < g2 And y >= C.Box(1) And y < C.Box(3) Then
                Gather C, y, g1, g2, s + (g1 - X1) * 4^, Room2 + n * 4
            End If
            If Not (asIs Or C.Early) Then Translate C.S, m, s, n, mNow.Fore, mNow.Back, C.One
        End If
        If mDepth = 32 Then
            d = m.Row(y) + X1 * 4^
        Else
            d = Room2
            If Not plain Then m.ReadWords X1, y, n, d
        End If
        If plain Then
            If mDepth = 32 Then MemCopy d, s, n * 4 Else m.WriteWords X1, y, n, s
        Else
            If C.Tile <> 0 Then MixTiled C, d, s, X1, X2, y Else MixRow C, d, s, d + n * 4
            If mDepth <> 32 Then m.WriteWords X1, y, n, d
        End If
    Next
End Sub

Private Sub MixRow(C As BlitPlan, ByVal D As LongLong, ByVal S As LongLong, ByVal Ends As LongLong)
    Dim k0 As Long, k1 As Long, k2 As Long, k3 As Long, v As Long
    k0 = C.K0: k1 = C.K1: k2 = C.K2: k3 = C.K3
    Do While D < Ends
        v = MemLong(D)
        MemLong(D) = k0 Xor (k1 And v) Xor (MemLong(S) And (k2 Xor (k3 And v)))
        D = D + 4: S = S + 4
    Loop
End Sub

Private Sub MixTiled(C As BlitPlan, ByVal D As LongLong, ByVal S As LongLong, ByVal X1 As Long, ByVal X2 As Long, ByVal Y As Long)
    Dim x As Long, v As Long, row As LongLong
    row = C.Tile + TileY(Y) * CLngLng(mTileW) * 4
    For x = X1 To X2 - 1
        PlanMasks C, MemLong(row + TileX(x) * 4^)
        v = MemLong(D)
        MemLong(D) = C.K0 Xor (C.K1 And v) Xor (MemLong(S) And (C.K2 Xor (C.K3 And v)))
        D = D + 4: S = S + 4
    Next
End Sub

' The source's words for a row of another size, at P. Room: for a whole row of the source.
Private Sub Gather(C As BlitPlan, ByVal Y As Long, ByVal X1 As Long, ByVal X2 As Long, ByVal P As LongLong, ByVal Room As LongLong)
    Dim wide As Long, r2 As Long, r As Long, x As Long, k As Long, row As LongLong, v As Long, q As LongLong, a As LongLong, many As Boolean
    JoinedAt C.Y, Y, C.Mode, wide, r2
    many = C.X.M > C.X.N And C.Mode < 3
    For r = wide To r2
        If C.S.Depth = 32 Then
            row = C.S.Row(r)
        Else
            row = Room
            C.S.ReadWords 0, r, C.S.Wide, row
            If C.Early Then Translate C.S, mNow.Map, row, C.S.Wide, mNow.Fore, mNow.Back, C.One
        End If
        a = C.Cols + (X1 - C.Box(0)) * 8^
        q = P
        If Not many And r = wide Then
            For x = X1 To X2 - 1
                MemLong(q) = MemLong(row + MemLong(a) * 4^)
                q = q + 4: a = a + 8
            Next
        Else
            For x = X1 To X2 - 1
                v = MemLong(row + MemLong(a) * 4^)
                For k = MemLong(a) + 1 To MemLong(a + 4)
                    If C.Mode = 1 Then v = v And MemLong(row + k * 4^) Else v = v Or MemLong(row + k * 4^)
                Next
                If r > wide Then If C.Mode = 1 Then v = v And MemLong(q) Else v = v Or MemLong(q)
                MemLong(q) = v
                q = q + 4: a = a + 8
            Next
        End If
    Next
End Sub

' ---------------------------------------------------------------- blending

' GdiAlphaBlend: the pixels of Src (blue, green, red times alpha, alpha) over what is there. Alpha: of the whole, 0 to 255; Own: the pixels have theirs.
Friend Function Blend(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Src As GdiDc, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long, ByVal SH As Long, ByVal Alpha As Long, ByVal Own As Boolean) As Boolean
    Dim c As BlitPlan, b(0 To 3) As Long, s As GdiBitmap, i As Long, a As LongLong, l As Long, t As Long, r As Long, d As Long
    Dim room As LongLong, y1 As Long
    Set Src = Src.Shown(SX, SY, SW, SH)
    Set s = Src.Map
    If mNow.Map Is Nothing Or s Is Nothing Then Exit Function
    If W = 0 Or H = 0 Then Blend = True: Exit Function
    SX = SX + Src.OrgX: SY = SY + Src.OrgY
    If W < 0 Or H < 0 Or SW < 0 Or SH < 0 Or SX < 0 Or SY < 0 Then Exit Function
    If SX + CLngLng(SW) > s.Wide Or SY + CLngLng(SH) > s.High Or (Own And s.Depth <> 32) Then Exit Function
    Blend = True
    If Not PlanAxes(c, X + mOrgX, Y + mOrgY, W, H, SX, SY, SW, SH, s, True) Then Exit Function
    If s Is mNow.Map Then Set s = s.Copy()
    Set c.S = s
    c.Mode = 3
    PlanColumns c
    For i = 0 To 3: b(i) = c.Box(i): Next
    room = MemAlloc((b(2) - b(0) + s.Wide) * 8^)
    For i = 0 To mClip.Count - 1
        a = mClip.At + i * 16^
        l = MemLong(a): t = MemLong(a + 4): r = MemLong(a + 8): d = MemLong(a + 12)
        If l < b(0) Then l = b(0)
        If t < b(1) Then t = b(1)
        If r > b(2) Then r = b(2)
        If d > b(3) Then d = b(3)
        If l < r Then
            For y1 = t To d - 1
                Gather c, y1, l, r, room, room + (r - l) * 4^
                If s.Depth <> 32 Then ToColors s, room, r - l
                BlendRow l, y1, r - l, room, Alpha, Own
            Next
        End If
    Next
    mNow.Map.Touch b(0), b(1), b(2), b(3)
    MemFree room
    MemFree c.Cols
End Function

' N words of a bitmap become colors.
Private Sub ToColors(ByVal S As GdiBitmap, ByVal P As LongLong, ByVal N As Long)
    Dim i As LongLong
    For i = P To P + (N - 1) * 4^ Step 4: MemLong(i) = S.ColorOf(MemLong(i), Swapped(mNow.Fore), Swapped(mNow.Back)): Next
End Sub

' N pixels at P over those from X, Y on (in the bitmap's coordinates).
Friend Sub BlendRow(ByVal X As Long, ByVal Y As Long, ByVal N As Long, ByVal P As LongLong, ByVal Alpha As Long, ByVal Own As Boolean)
    Dim d As LongLong, i As Long, s As Long, a As Long, few(0 To 255) As Long, words As LongLong, m As GdiBitmap
    Set m = mNow.Map
    If mDepth = 32 Then
        d = m.Row(Y) + X * 4^
    Else
        words = VarPtr(few(0))
        If N > 256 Then words = MemAlloc(N * 4^)
        m.ReadWords X, Y, N, words
        ToColors m, words, N
        d = words
    End If
    For i = 1 To N
        s = MemLong(P)
        If Own Then a = (s And &HFF000000^) \ 16777216 Else a = 255
        If Alpha < 255 Then
            If a = 255 Then
                s = Mixed(s, MemLong(d), Alpha)
            ElseIf a = 0 Then
                s = 0
            Else
                s = Times(s, Alpha)
                a = (s And &HFF000000^) \ 16777216
            End If
        End If
        If a = 255 Then
            MemLong(d) = s
        ElseIf a > 0 Or s <> 0 Then
            MemLong(d) = Plus(s, Times(MemLong(d), 255 - a))
        End If
        P = P + 4: d = d + 4
    Next
    If mDepth = 32 Then Exit Sub
    For i = 0 To N - 1: MemLong(words + i * 4^) = m.WordOf(MemLong(words + i * 4^) And &HFFFFFF): Next
    m.WriteWords X, Y, N, words
    If N > 256 Then MemFree words
End Sub

' A of 255 parts of pixel S and the rest of D.
Private Function Mixed(ByVal S As Long, ByVal D As Long, ByVal A As Long) As Long
    Dim x As LongLong, y As LongLong
    x = (S And &HFF00FF) * CLngLng(A) + (D And &HFF00FF) * (255 - CLngLng(A)) + &H800080
    x = ((x + ((x \ 256) And &HFF00FF)) \ 256) And &HFF00FF
    y = (((S And &HFF00FF00^) \ 256) And &HFF00FF) * CLngLng(A) + (((D And &HFF00FF00^) \ 256) And &HFF00FF) * (255 - CLngLng(A)) + &H800080
    Mixed = AsLong(x Or ((y + ((y \ 256) And &HFF00FF)) And &HFF00FF00^))
End Function

Private Function AsLong(ByVal V As LongLong) As Long
    If V > 2147483647 Then V = V - 4294967296^
    AsLong = V
End Function

' All four parts of a pixel times A / 255, to the nearest.
Private Function Times(ByVal V As Long, ByVal A As Long) As Long
    Dim x As LongLong, y As LongLong
    ' two parts at a time, with room between them
    x = (V And &HFF00FF) * CLngLng(A) + &H800080
    x = ((x + ((x \ 256) And &HFF00FF)) \ 256) And &HFF00FF
    y = (((V And &HFF00FF00^) \ 256) And &HFF00FF) * CLngLng(A) + &H800080
    y = (y + ((y \ 256) And &HFF00FF)) And &HFF00FF00^
    Times = AsLong(x Or y)
End Function

' The sum of two pixels (parts that are more than 255 run over into the next, as GDI's do).
Private Function Plus(ByVal A As Long, ByVal B As Long) As Long
    Plus = AsLong((CLngLng(A) + B) And 4294967295^)
End Function

' A picture of 8 bits for each pixel, how much of it the color covers (255 all), drawn in the text color at a place in the program's coordinates.
Friend Sub Glyph(ByVal X As Long, ByVal Y As Long, ByVal Bits As LongLong, ByVal Stride As LongLong, ByVal Wide As Long, ByVal High As Long)
    Dim i As Long, a As LongLong, l As Long, t As Long, r As Long, b As Long, k As Long, c As Long, n As Long, p As LongLong, d As LongLong, word As Long
    If mNow.Map Is Nothing Or Wide <= 0 Or High <= 0 Then Exit Sub
    X = ToX(X): Y = ToY(Y)
    X = X + mOrgX: Y = Y + mOrgY
    c = Swapped(mNow.Fore): word = WordFor(mNow.Fore)
    For i = 0 To mClip.Count - 1
        a = mClip.At + i * 16^
        l = MemLong(a): t = MemLong(a + 4): r = MemLong(a + 8): b = MemLong(a + 12)
        If l < X Then l = X
        If t < Y Then t = Y
        If r > X + Wide Then r = X + Wide
        If b > Y + High Then b = Y + High
        For t = t To b - 1
            p = Bits + (t - Y) * Stride - X
            d = mNow.Map.Row(t)
            For k = l To r - 1
                n = MemByte(p + k)
                If n <> 0 Then
                    If mDepth <> 32 Then
                        If n = 255 Then mNow.Map.WriteWords k, t, 1, VarPtr(word) Else CoverDot k, t, c, n
                    ElseIf n = 255 Then
                        MemLong(d + k * 4^) = c
                    Else
                        MemLong(d + k * 4^) = Plus(Times(c, n), Times(MemLong(d + k * 4^), 255 - n))
                    End If
                End If
            Next
        Next
    Next
    Mark X - mOrgX, Y - mOrgY, X - mOrgX + Wide, Y - mOrgY + High
End Sub

Private Sub CoverDot(ByVal X As Long, ByVal Y As Long, ByVal Color As Long, ByVal N As Long)
    Dim v As Long
    mNow.Map.ReadWords X, Y, 1, VarPtr(v)
    v = Plus(Times(Color, N), Times(mNow.Map.ColorOf(v, 0, &HFFFFFF), 255 - N))
    v = mNow.Map.WordOf(v And &HFFFFFF)
    mNow.Map.WriteWords X, Y, 1, VarPtr(v)
End Sub
