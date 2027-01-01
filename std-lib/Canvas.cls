VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Canvas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What is drawn on: the area of a form or a PictureBox, its units, the pen, and the picture in memory of AutoRedraw
' (vb6-lang/20-forms.md "The drawing model"). A Visual has one from the first use on.
Option Explicit

Public Units As Scales

Private mOwner As LongLong        ' the Visual
Private mX As Long                ' the pen: CurrentX and CurrentY, in twips from the corner
Private mY As Long
Private mMode As Long             ' DrawMode
Private mStyle As Long            ' DrawStyle
Private mWidth As Long            ' DrawWidth
Private mFill As Long             ' FillStyle
Private mFillColor As Long
Private mClear As Boolean         ' FontTransparent
Private mAuto As Boolean          ' AutoRedraw
Private mOwn As Boolean           ' HasDC: the window keeps its device context
Private mBare As Boolean          ' it has no window to keep one of
Private mWinDc As LongLong        ' the window's, 0 when it is not held
Private mPaintDc As LongLong      ' while Paint runs
Private mMemDc As LongLong        ' of the picture in memory, 0 when there is none
Private mBmp As LongLong
Private mBits As LongLong         ' its pixels
Private mFirstBmp As LongLong     ' what the memory's context had before
Private mImage As StdPicture      ' the same for the program: Image
Private mPicture As StdPicture    ' Picture: behind the drawings
Private mPixW As Long             ' its size
Private mPixH As Long
Private mSynced As LongLong       ' the context that has the pen, the brush, the font and the colors of the properties
Private mGiven As Boolean         ' the program has asked for hDC: a changed property is seen there at once
Private mPen As LongLong
Private mBrush As LongLong
Private mPen2 As LongLong         ' the last pen of another color than ForeColor
Private mPen2Color As Long
Private mBrush2 As LongLong       ' and the last brush of BF
Private mBrush2Color As Long
Private mPerX As Double           ' pixels in a twip
Private mPerY As Double
Private mPaper As Boolean         ' a printer's page, so many pixels high
Private mHigh As Long
#If GtkControls Then
Private mKeeps As Boolean
Private mEven As Boolean           ' on GTK's forms: gray edges of letters, and the colors that texts had
Private mInks(0 To 15) As Long
Private mInkCount As Long
#End If

Private Sub Class_Initialize()
    Set Units = New Scales
    mPerX = ScreenDpi() / 1440#: mPerY = mPerX
    mMode = 13: mWidth = 1: mFill = 1: mClear = True: mOwn = True
End Sub

Private Sub Class_Terminate()
    Drop
End Sub

Public Sub Start(ByVal Owner As LongLong)
    mOwner = Owner
End Sub

' It is a printer's page.
Public Sub SetPaper(ByVal DpiX As Long, ByVal DpiY As Long, ByVal High As Long)
    mPaper = True: mHigh = High
    mPerX = DpiX / 1440#: mPerY = DpiY / 1440#
    Units.SetPixel 1 / mPerX, 1 / mPerY
    Changed
End Sub

' The pen goes to the corner.
Public Sub Home()
    mX = 0: mY = 0
End Sub

' All as Other has it, but for what is drawn (the size of the area comes from the window).
Public Sub CopyFrom(ByVal Other As Canvas)
    If Other.Units.Mode = 0 Then
        Units.OriginX = Other.Units.OriginX: Units.OriginY = Other.Units.OriginY
        Units.SizeX = Other.Units.SizeX: Units.SizeY = Other.Units.SizeY
    Else
        Units.Mode = Other.Units.Mode
    End If
    DrawMode = Other.DrawMode: DrawStyle = Other.DrawStyle: DrawWidth = Other.DrawWidth
    FillStyle = Other.FillStyle: FillColor = Other.FillColor: FontTransparent = Other.FontTransparent
    HasDC = Other.HasDC
    Set mPicture = Other.Picture
    AutoRedraw = Other.AutoRedraw
End Sub

' Its window goes: everything of Windows' is given back.
Public Sub Drop()
    Forget
    If mPen2 <> 0 Then Win32.DeleteObject mPen2: mPen2 = 0
    If mBrush2 <> 0 Then Win32.DeleteObject mBrush2: mBrush2 = 0
    If mWinDc <> 0 Then VisualAt(mOwner).CloseContext mWinDc: mWinDc = 0
    FreeImage
End Sub

' (A program that has Image keeps its bitmap.)
Private Sub FreeImage()
    If mMemDc = 0 Then Exit Sub
    Win32.SelectObject mMemDc, mFirstBmp
    Win32.DeleteDC mMemDc
    If mImage Is Nothing Then Win32.DeleteObject mBmp Else mImage.Released
    Set mImage = Nothing
    mMemDc = 0: mBmp = 0
End Sub

' ---------------------------------------------------------------- the device contexts

' Nothing of the properties is selected anywhere any more.
Private Sub Forget()
    Unhook mWinDc
    Unhook mMemDc
    If mPen <> 0 Then Win32.DeleteObject mPen: mPen = 0
    If mBrush <> 0 Then Win32.DeleteObject mBrush: mBrush = 0
    mSynced = 0
End Sub

Private Sub Unhook(ByVal Dc As LongLong)
    If Dc = 0 Then Exit Sub
    Win32.SelectObject Dc, Win32.GetStockObject(7)       ' BLACK_PEN
    Win32.SelectObject Dc, Win32.GetStockObject(0)       ' WHITE_BRUSH
    Win32.SelectObject Dc, Win32.GetStockObject(13)      ' SYSTEM_FONT
End Sub

' A property that the drawing depends on has changed.
Public Sub Changed()
    If mPen = 0 And mBrush = 0 And mSynced = 0 Then Exit Sub
    Forget
    If mGiven Then Sync Target()
End Sub

' The context that drawing goes to now.
Private Function Target() As LongLong
    If mAuto Then
        If mMemDc = 0 Then MakeImage
        Target = mMemDc
    ElseIf mPaintDc <> 0 Then
        Target = mPaintDc
    Else
        If mWinDc = 0 Then mWinDc = VisualAt(mOwner).OpenContext()
        Target = mWinDc
    End If
End Function

Private Sub Sync(ByVal Dc As LongLong)
    Dim v As Visual
    If mSynced = Dc Then Exit Sub
    Set v = VisualAt(mOwner)
    If mPen = 0 Then mPen = Win32.CreatePen(mStyle, mWidth, RealColor(v.OwnFore))
    If mBrush = 0 Then mBrush = FillBrush()
    Win32.SelectObject Dc, mPen
    Win32.SelectObject Dc, mBrush
    Win32.SelectObject Dc, v.OwnFont.Handle()
#If GtkControls Then
    If mEven Then Win32.SelectObject Dc, v.OwnFont.Even()
#End If
    Win32.SetTextColor Dc, RealColor(v.OwnFore)
    Win32.SetBkColor Dc, RealColor(v.OwnBack)
    Win32.SetBkMode Dc, IIf(mClear, 1, 2)
    Win32.SetROP2 Dc, mMode
    mSynced = Dc
End Sub

' FillStyle and FillColor. (6 upward and 7 downward diagonals are the other way round in Windows' numbers.)
Private Function FillBrush() As LongLong
    Select Case mFill
    Case 0: FillBrush = Win32.CreateSolidBrush(RealColor(mFillColor))
    Case 1: FillBrush = Win32.GetStockObject(5)          ' HOLLOW_BRUSH
    Case Else: FillBrush = Win32.CreateHatchBrush(mFill - 2, RealColor(mFillColor))
    End Select
End Function

' Something is drawn: a printer's page begins.
Private Sub Ink()
    If mPaper Then VisualAt(mOwner).Inked
End Sub

' The context with all the properties, for a drawing or a measure.
Private Function Begin() As LongLong
    Begin = Target()
    Sync Begin
End Function

' Its end: what was drawn into memory is to be shown.
Private Sub Finish()
    If mAuto Then
        VisualAt(mOwner).Spoil 0, False
    ElseIf (Not mOwn Or mBare) And mWinDc <> 0 Then
        LetWindow
    End If
End Sub

Private Sub LetWindow()
    Unhook mWinDc
    VisualAt(mOwner).CloseContext mWinDc
    mWinDc = 0: mSynced = 0
End Sub

' What it is on has no window of its own to draw on now (Wanted), or has one again: a context is kept for no longer than a drawing.
Friend Property Let IsBare(ByVal Wanted As Boolean)
    If mWinDc <> 0 Then LetWindow
    mBare = Wanted
End Property

' A pen of another color for one drawing.
Private Function PenOf(ByVal Color As Long) As LongLong
    If mPen2 <> 0 And mPen2Color <> Color Then Win32.DeleteObject mPen2: mPen2 = 0
    If mPen2 = 0 Then mPen2 = Win32.CreatePen(mStyle, mWidth, RealColor(Color)): mPen2Color = Color
    PenOf = mPen2
End Function

Private Function BrushOf(ByVal Color As Long) As LongLong
    If mBrush2 <> 0 And mBrush2Color <> Color Then Win32.DeleteObject mBrush2: mBrush2 = 0
    If mBrush2 = 0 Then mBrush2 = Win32.CreateSolidBrush(RealColor(Color)): mBrush2Color = Color
    BrushOf = mBrush2
End Function

Private Sub PenChanged()
    If mPen2 <> 0 Then Win32.DeleteObject mPen2: mPen2 = 0
    Changed
End Sub

' ---------------------------------------------------------------- the picture in memory

Private Sub MakeImage()
    Dim w As Long, h As Long
    VisualAt(mOwner).ImageSize w, h
    NewImage w, h
End Sub

Private Sub NewImage(ByVal Wide As Long, ByVal High As Long)
    Dim dc As LongLong, h(0 To 9) As Long      ' BITMAPINFOHEADER
    mPixW = Wide: mPixH = High
    h(0) = 40: h(1) = mPixW: h(2) = mPixH: h(3) = &H200001       ' a plane, 32 bits
    dc = Win32.GetDC(0)
    mMemDc = Win32.CreateCompatibleDC(dc)
    mBmp = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(mBits), 0, 0)
    Win32.ReleaseDC 0, dc
    If mBmp = 0 Then
        Win32.DeleteDC mMemDc
        mMemDc = 0
        FormError 480
    End If
    mFirstBmp = Win32.SelectObject(mMemDc, mBmp)
    ClearArea mMemDc, mPixW, mPixH
End Sub

' The same in another size, with what was drawn.
Private Sub Remake(ByVal Wide As Long, ByVal High As Long)
    Dim dc As LongLong, bmp As LongLong, first As LongLong, w As Long, h As Long, i As StdPicture
    Forget
    dc = mMemDc: bmp = mBmp: first = mFirstBmp: w = mPixW: h = mPixH
    Set i = mImage
    Set mImage = Nothing
    NewImage Wide, High
    Win32.BitBlt mMemDc, 0, 0, w, h, dc, 0, 0, &HCC0020
    Win32.SelectObject dc, first
    Win32.DeleteDC dc
    If i Is Nothing Then Win32.DeleteObject bmp Else i.Released
End Sub

' The area has another size. (The picture in memory only grows, so nothing drawn is lost when it is smaller for a while.)
Public Sub Resized(ByVal Wide As Long, ByVal High As Long)
    If mMemDc = 0 Then Exit Sub
    If Wide <= mPixW And High <= mPixH Then Exit Sub
    Remake IIf(Wide > mPixW, Wide, mPixW), IIf(High > mPixH, High, mPixH)
End Sub

Public Property Get Image() As StdPicture
    Dim w As Long, h As Long
    If mMemDc = 0 Then MakeImage
    VisualAt(mOwner).ImageSize w, h
    If w <> mPixW Or h <> mPixH Then Remake w, h
    If mImage Is Nothing Then
        Set mImage = New StdPicture
        mImage.TakeImage mBmp, mBits, mPixW, mPixH, mMemDc
    End If
    Set Image = mImage
End Property

Public Property Get Picture() As StdPicture
    If mPicture Is Nothing Then Set mPicture = NoPicture()
    Set Picture = mPicture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    If NewPicture Is Nothing Then Set mPicture = NoPicture() Else Set mPicture = NewPicture.Still()
    Restart
End Property

' The background without anything drawn on it.
Public Sub ClearArea(ByVal Dc As LongLong, ByVal Wide As Long, ByVal High As Long)
    Dim r(0 To 3) As Long
    r(2) = Wide: r(3) = High
    Win32.FillRect Dc, VarPtr(r(0)), VisualAt(mOwner).BackBrush()
    If mPicture Is Nothing Then Exit Sub
    If Not mPicture.IsEmpty Then mPicture.Draw Dc, 0, 0, mPicture.PixW, mPicture.PixH, 0, 0, mPicture.PixW, mPicture.PixH, vbSrcCopy
End Sub

' What is behind the drawings of Paint: the picture in memory when there is one, else the plain background.
Public Sub Backdrop(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long
    If VisualAt(mOwner).SeesThrough Then VisualAt(mOwner).Beneath Dc, mMemDc: Exit Sub
    Win32.GetClientRect VisualAt(mOwner).Handle, VarPtr(r(0))
    ' (without AutoRedraw the memory does not grow with the window)
    If mMemDc = 0 Or r(2) > mPixW Or r(3) > mPixH Then ClearArea Dc, r(2), r(3)
    If mMemDc <> 0 Then Win32.BitBlt Dc, 0, 0, r(2), r(3), mMemDc, 0, 0, &HCC0020     ' SRCCOPY
End Sub

' Paint begins (its context) or ends (0).
Public Sub Painting(ByVal Dc As LongLong)
    If Dc = 0 And mSynced = mPaintDc And Not mOwn Then Unhook mPaintDc: mSynced = 0
    mPaintDc = Dc
End Sub

' The background has another color or picture: what was drawn is gone.
Public Sub Restart()
#If GtkControls Then
    If mKeeps Then Exit Sub
#End If
    If mMemDc <> 0 Then ClearArea mMemDc, mPixW, mPixH
End Sub

#If GtkControls Then
' GtkPainter.Restyle: another background does not clear the picture in memory.
Friend Property Let Keeps(ByVal Wanted As Boolean)
    mKeeps = Wanted
End Property

Friend Property Let Even(ByVal Wanted As Boolean)
    mEven = Wanted
End Property

Private Sub NoteInk(ByVal Color As Long)
    Dim i As Long
    For i = 0 To IIf(mInkCount > 16, 16, mInkCount) - 1
        If mInks(i) = Color Then Exit Sub
    Next
    mInks(mInkCount And 15) = Color
    mInkCount = mInkCount + 1
End Sub

' In the picture in memory the background becomes NewBack and the text color NewFore; the edges of letters, which are between the background and a color
' that texts had, become the same between the new ones.
Friend Sub Retint(ByVal Back As Long, ByVal NewBack As Long, ByVal Fore As Long, ByVal NewFore As Long)
    Dim i As LongLong, p As LongLong, c As Long, was As Long, now As Long, k As Long, inks As Long
    If mMemDc = 0 Then Exit Sub
    Win32.GdiFlush
    was = -1
    inks = IIf(mInkCount > 16, 16, mInkCount)
    p = mBits
    For i = 1 To CLngLng(mPixW) * mPixH
        c = MemLong(p) And &HFFFFFF
        If c <> was Then
            was = c: now = c
            If c = Back Then
                now = NewBack
            ElseIf c = Fore Then
                now = NewFore
            ElseIf Not Between(now, Back, NewBack, Fore, NewFore) Then
                For k = 0 To inks - 1
                    If c = mInks(k) Then Exit For
                    If mInks(k) <> Fore Then If Between(now, Back, NewBack, mInks(k), mInks(k)) Then Exit For
                Next
            End If
        End If
        If now <> c Then MemLong(p) = now
        p = p + 4
    Next
    For k = 0 To inks - 1
        If mInks(k) = Fore Then mInks(k) = NewFore
    Next
End Sub

' C is between Back and Fore, the same part of the way in each of the three colors: then it gets its place between the new ones.
Private Function Between(ByRef C As Long, ByVal Back As Long, ByVal NewBack As Long, ByVal Fore As Long, ByVal NewFore As Long) As Boolean
    Dim k As Long, b As Long, f As Long, part As Double, most As Long, v As Long
    For k = 0 To 16 Step 8
        b = (Back \ 2 ^ k) And 255: f = (Fore \ 2 ^ k) And 255
        If Abs(f - b) > most Then most = Abs(f - b): part = (((C \ 2 ^ k) And 255) - b) / (f - b)
    Next
    If most < 32 Or part <= 0 Or part >= 1 Then Exit Function
    For k = 0 To 16 Step 8
        b = (Back \ 2 ^ k) And 255: f = (Fore \ 2 ^ k) And 255
        If Abs(b + part * (f - b) - ((C \ 2 ^ k) And 255)) > 3 Then Exit Function
        b = (NewBack \ 2 ^ k) And 255: f = (NewFore \ 2 ^ k) And 255
        v = v Or CLng(b + part * (f - b)) * 2 ^ k
    Next
    C = v
    Between = True
End Function
#End If

' ---------------------------------------------------------------- places

' Twips to the nearest pixel, and back to whole twips.
' The pen's place in pixels.
Friend Sub PenPixels(P() As Long)
    P(0) = PixX(mX): P(1) = PixY(mY)
End Sub

Private Function PixX(ByVal Twips As Long) As Long
    PixX = Int(Twips * mPerX + 0.5)
End Function

Private Function PixY(ByVal Twips As Long) As Long
    PixY = Int(Twips * mPerY + 0.5)
End Function

Private Function BackX(ByVal Pixels As LongLong) As Long
    BackX = Int(Pixels / mPerX + 0.5)
End Function

Private Function BackY(ByVal Pixels As LongLong) As Long
    BackY = Int(Pixels / mPerY + 0.5)
End Function

' ---------------------------------------------------------------- the members

Public Property Get PenX() As Single
    PenX = Units.PlaceX(mX)
End Property

Public Property Let PenX(ByVal V As Single)
    mX = Units.TwipsX(V)
End Property

Public Property Get PenY() As Single
    PenY = Units.PlaceY(mY)
End Property

Public Property Let PenY(ByVal V As Single)
    mY = Units.TwipsY(V)
End Property

Public Property Get DrawMode() As Integer
    DrawMode = mMode
End Property

Public Property Let DrawMode(ByVal V As Integer)
    If V < 1 Or V > 16 Then RaiseNumber 380
    mMode = V
    Changed
End Property

Public Property Get DrawStyle() As Integer
    DrawStyle = mStyle
End Property

Public Property Let DrawStyle(ByVal V As Integer)
    If V < 0 Or V > 6 Then RaiseNumber 380
    mStyle = V
    PenChanged
End Property

Public Property Get DrawWidth() As Integer
    DrawWidth = mWidth
End Property

Public Property Let DrawWidth(ByVal V As Integer)
    If V < 1 Then RaiseNumber 380
    mWidth = V
    PenChanged
End Property

Public Property Get FillStyle() As Integer
    FillStyle = mFill
End Property

Public Property Let FillStyle(ByVal V As Integer)
    If V < 0 Or V > 7 Then RaiseNumber 380
    mFill = V
    Changed
End Property

Public Property Get FillColor() As Long
    FillColor = mFillColor
End Property

Public Property Let FillColor(ByVal V As Long)
    CheckColor V
    mFillColor = V
    Changed
End Property

Public Property Get FontTransparent() As Boolean
    FontTransparent = mClear
End Property

Public Property Let FontTransparent(ByVal V As Boolean)
    mClear = V
    Changed
End Property

Public Property Get AutoRedraw() As Boolean
    AutoRedraw = mAuto
End Property

Public Property Let AutoRedraw(ByVal V As Boolean)
    If V = mAuto Then Exit Property
    If mAuto Then VisualAt(mOwner).UpdateNow       ' what waits to be shown is of the picture in memory
    mAuto = V
    mSynced = 0
    If mGiven Then Sync Target()
End Property

Public Property Get HasDC() As Boolean
    HasDC = mOwn
End Property

Public Property Let HasDC(ByVal V As Boolean)
    mOwn = V
End Property

Public Property Get Context() As LongLong
    Context = Begin()
    mGiven = True
End Property

Public Sub SetScale(ByVal Flags As Integer, X1 As Variant, Y1 As Variant, X2 As Variant, Y2 As Variant)
    Dim a As Single, b As Single, w As Single, h As Single
    If Flags = 0 Then Units.Mode = 1: Exit Sub
    a = X1: b = Y1: w = X2 - a: h = Y2 - b
    If w = 0 Or h = 0 Then RaiseNumber 11
    Units.OriginX = a: Units.OriginY = b
    Units.SizeX = w: Units.SizeY = h
End Sub

' ---------------------------------------------------------------- drawing

' Flags: 1 Step before the first point, 2 a color is given, 4 a first point is given, 8 Step before the second, 16 B, 32 BF.
Public Sub DrawLine(ByVal Flags As Integer, ByVal X1 As Single, ByVal Y1 As Single, ByVal X2 As Single, ByVal Y2 As Single, ByVal Color As Long)
    Dim ax As Long, ay As Long, bx As Long, by As Long, dc As LongLong, pen As LongLong, brush As LongLong, t As Long
    If (Flags And 5) = 4 Then
        ax = Units.TwipsX(X1): ay = Units.TwipsY(Y1)
    Else
        ax = mX + Units.StepX(X1): ay = mY + Units.StepY(Y1)
    End If
    If (Flags And 8) = 0 Then
        bx = Units.TwipsX(X2): by = Units.TwipsY(Y2)
    Else
        bx = ax + Units.StepX(X2): by = ay + Units.StepY(Y2)
    End If
    mX = bx: mY = by
    ax = PixX(ax): ay = PixY(ay): bx = PixX(bx): by = PixY(by)
    If (Flags And 2) = 0 Then Color = VisualAt(mOwner).OwnFore
    Ink
    dc = Begin()
    If (Flags And 2) <> 0 Then pen = Win32.SelectObject(dc, PenOf(Color))
    If (Flags And 48) = 0 Then
        Win32.MoveToEx dc, ax, ay, 0
        Win32.LineTo dc, bx, by
    Else
        If ax > bx Then t = ax: ax = bx: bx = t
        If ay > by Then t = ay: ay = by: by = t
        If (Flags And 32) <> 0 Then brush = Win32.SelectObject(dc, BrushOf(Color))
        If (Flags And 32) <> 0 And ax = bx And ay = by Then
            Win32.MoveToEx dc, ax, ay, 0                  ' (Rectangle draws nothing of this size)
            Win32.LineTo dc, ax, ay + 1
        ElseIf mStyle = 5 Then
            Win32.Rectangle dc, ax + 1, ay + 1, bx + 1, by + 1
        Else
            Win32.Rectangle dc, ax, ay, bx + 1, by + 1
        End If
        If brush <> 0 Then Win32.SelectObject dc, brush
    End If
    If pen <> 0 Then Win32.SelectObject dc, pen
    Finish
End Sub

' Flags: 1 Step, 2 a color, 64 a start, 128 an end, 256 an aspect is given.
Public Sub DrawCircle(ByVal Flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal Radius As Single, ByVal Color As Long, _
    ByVal First As Single, ByVal Last As Single, ByVal Aspect As Single)
    Dim cx As Long, cy As Long, rx As Long, ry As Long, dc As LongLong, pen As LongLong, r As Double, a As Double
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long, f As Double, l As Double, x0 As Long, y0 As Long, xe As Long, ye As Long, whole As Boolean
    If (Flags And 256) = 0 Then Aspect = 1
    If (Flags And 128) = 0 Then Last = 6.283185
    If Radius < 0 Or Abs(First) > 6.28319 Or Abs(Last) > 6.28319 Then RaiseNumber 5
    If (Flags And 1) = 0 Then
        cx = Units.TwipsX(X): cy = Units.TwipsY(Y)
    Else
        cx = mX + Units.StepX(X): cy = mY + Units.StepY(Y)
    End If
    a = Aspect: r = Units.TwipsWide(Radius)
    If a > 1 Then
        rx = r / a: ry = r
    Else
        rx = r: ry = r * Abs(a)
    End If
    mX = cx: mY = cy
    x0 = PixX(cx - rx): y0 = PixY(cy - ry): xe = PixX(cx + rx) + 1: ye = PixY(cy + ry) + 1
    cx = PixX(cx): cy = PixY(cy): rx = PixX(rx): ry = PixY(ry)
    Ink
    dc = Begin()
    If (Flags And 2) <> 0 Then pen = Win32.SelectObject(dc, PenOf(Color))
    If (Flags And 192) = 0 Then
        Win32.Ellipse dc, x0, y0, xe, ye
    Else
        f = Abs(CDbl(First)): l = Abs(CDbl(Last))
        x1 = cx + rx * Cos(f): y1 = cy - ry * Sin(f)
        x2 = cx + rx * Cos(l): y2 = cy - ry * Sin(l)
        l = l - f
        If l < 0 Then l = l + 6.28318530717959
        If x1 = x2 And y1 = y2 And l > 0 And l < 3 Then
            ' an arc too small to see (Windows would draw it all the way round)
            If First >= 0 Then Win32.MoveToEx dc, x1, y1, 0: Win32.LineTo dc, x1, y1 + 1
        ElseIf First < 0 And Last < 0 Then
            whole = True
            Win32.Pie dc, x0, y0, xe, ye, x1, y1, x2, y2
        Else
            Win32.Arc dc, x0, y0, xe, ye, x1, y1, x2, y2
        End If
        If Not whole Then
            If First < 0 Then Win32.MoveToEx dc, cx, cy, 0: Win32.LineTo dc, x1, y1
            If Last < 0 Then Win32.MoveToEx dc, cx, cy, 0: Win32.LineTo dc, x2, y2
        End If
    End If
    If pen <> 0 Then Win32.SelectObject dc, pen
    Finish
End Sub

' Flags: 1 Step, 2 a color is given.
Public Sub DrawPoint(ByVal Flags As Integer, ByVal X As Single, ByVal Y As Single, ByVal Color As Long)
    Dim px As Long, py As Long, dc As LongLong, pen As LongLong
    If (Flags And 1) = 0 Then
        mX = Units.TwipsX(X): mY = Units.TwipsY(Y)
    Else
        mX = mX + Units.StepX(X): mY = mY + Units.StepY(Y)
    End If
    px = PixX(mX): py = PixY(mY)
    Ink
    dc = Begin()
    If (Flags And 2) <> 0 Then pen = Win32.SelectObject(dc, PenOf(Color))
    Win32.MoveToEx dc, px, py, 0
    Win32.LineTo dc, px, py + 1
    If pen <> 0 Then Win32.SelectObject dc, pen
    Finish
End Sub

' PaintPicture: a part of a picture (all from X2, Y2 on, in the screen's pixels), at X1, Y1, in another size; sizes below 0 turn it round.
Public Sub DrawPicture(ByVal Pic As StdPicture, ByVal X1 As Single, ByVal Y1 As Single, Width1 As Variant, Height1 As Variant, _
    X2 As Variant, Y2 As Variant, Width2 As Variant, Height2 As Variant, Opcode As Variant)
    Dim x As Long, y As Long, w As Long, h As Long, sx As Long, sy As Long, sw As Long, sh As Long, op As Long, dc As LongLong, own As Double
    If Pic Is Nothing Then RaiseNumber 91
    If Pic.IsEmpty Then FormError 481
    op = vbSrcCopy
    If Not IsMissing(Opcode) Then op = Opcode
    If op <> vbSrcCopy And Pic.Type <> vbPicTypeBitmap Then RaiseNumber 5
    x = PixX(Units.TwipsX(X1)): y = PixY(Units.TwipsY(Y1))
    If Not IsMissing(X2) Then sx = ToPixels(Units.StepX(CSng(X2)))
    If Not IsMissing(Y2) Then sy = ToPixels(Units.StepY(CSng(Y2)))
    If IsMissing(Width2) Then sw = Pic.PixW - sx Else sw = ToPixels(Units.StepX(CSng(Width2)))
    If IsMissing(Height2) Then sh = Pic.PixH - sy Else sh = ToPixels(Units.StepY(CSng(Height2)))
    own = 1440# / ScreenDpi()                                              ' its own size: that on the screen
    If IsMissing(Width1) Then w = Int(sw * own * mPerX + 0.5) Else w = PixX(Units.StepX(CSng(Width1)))
    If IsMissing(Height1) Then h = Int(sh * own * mPerY + 0.5) Else h = PixY(Units.StepY(CSng(Height1)))
    If w = 0 Or h = 0 Or (IsMissing(Width1) And w < 0) Or (IsMissing(Height1) And h < 0) Then RaiseNumber 5
    Ink
    dc = Begin()
    Pic.Draw dc, x, y, w, h, sx, sy, sw, sh, op
    Finish
End Sub

' A picture in its own size at the corner, whatever the units are.
Public Sub Stamp(ByVal Pic As StdPicture)
    Dim own As Double
    own = 1440# / ScreenDpi()
    Ink
    Pic.Draw Begin(), 0, 0, Int(Pic.PixW * own * mPerX + 0.5), Int(Pic.PixH * own * mPerY + 0.5), 0, 0, Pic.PixW, Pic.PixH, vbSrcCopy
    Finish
End Sub

Public Function ColorAt(ByVal X As Single, ByVal Y As Single) As Long
    Dim px As Long, py As Long
    px = PixX(Units.TwipsX(X)): py = PixY(Units.TwipsY(Y))
    ColorAt = Win32.GetPixel(Target(), px, py)
End Function

Public Sub Clear()
    Dim r(0 To 3) As Long
    If mAuto Then
        Target
        ClearArea mMemDc, mPixW, mPixH
    ElseIf VisualAt(mOwner).SeesThrough And mPaintDc = 0 Then
        VisualAt(mOwner).Spoil 0, True
    Else
        Backdrop Target()
    End If
    Finish
    LineStart
    mY = BackY(PixY(Units.TwipsY(0)))
End Sub

' ---------------------------------------------------------------- text

' CurrentX of a new line: 0 in the units, at a whole pixel.
Private Sub LineStart()
    mX = BackX(PixX(Units.TwipsX(0)))
End Sub

' How many units of the text at P (Rest are left) are before the end of its line; Skip: how many the end itself has (0: none).
Private Function LineUnits(ByVal P As LongLong, ByVal Rest As LongLong, ByRef Skip As Long) As LongLong
    Dim i As LongLong, c As Long
    Skip = 0
    For i = 0 To Rest - 1
        c = MemInteger(P + i * 2)
        If c = 13 Or c = 10 Then
            Skip = 1
            If c = 13 And i < Rest - 1 Then If MemInteger(P + i * 2 + 2) = 10 Then Skip = 2
            Exit For
        End If
    Next
    LineUnits = i
End Function

Private Function HasTab(ByVal P As LongLong, ByVal N As LongLong) As Boolean
    Dim i As LongLong
    For i = 0 To N - 1
        If MemInteger(P + i * 2) = 9 Then HasTab = True: Exit Function
    Next
End Function

' The width of N units of text without tabs, in pixels.
Private Function PartWide(ByVal Dc As LongLong, ByVal P As LongLong, ByVal N As LongLong) As Long
    Dim high As Long, col As Long
    PartWide = Win32.GetTabbedTextExtentW(Dc, P, N, 0, 0) And 65535
    If N < 32 Then Exit Function
    Measure Dc, high, col
    If N * high * 2 > 65535 Then PartWide = PartWide(Dc, P, N \ 2) + PartWide(Dc, P + (N \ 2) * 2, N - N \ 2)    ' (Windows tells no more than 65535)
End Function

' The width of a part of a line (with the font's pairs of letters that stand closer, as TabbedTextOut draws it) that starts at X, in pixels. A tab goes on to the next stop, one every 8 columns from the left edge.
Private Function WideOf(ByVal Dc As LongLong, ByVal P As LongLong, ByVal N As LongLong, ByVal X As Long) As Long
    Dim high As Long, col As Long, i As LongLong, start As LongLong, at As Long
    If N = 0 Then Exit Function
    If HasTab(P, N) Then
        Measure Dc, high, col
        col = col * 8
        at = X
        For i = 0 To N
            If i = N Then
                high = 9
            Else
                high = MemInteger(P + i * 2)
            End If
            If high = 9 Then
                If i > start Then
                    at = at + PartWide(Dc, P + start * 2, i - start)
                End If
                If i < N Then at = (Int(at / col) + 1) * col
                start = i + 1
            End If
        Next
        WideOf = at - X
    Else
        WideOf = PartWide(Dc, P, N)
    End If
End Function

' The height of a line and the width of a column (the font's average width), in pixels.
Private Sub Measure(ByVal Dc As LongLong, ByRef High As Long, ByRef Column As Long)
    Dim tm(0 To 14) As Long                               ' TEXTMETRICW
    Win32.GetTextMetricsW Dc, VarPtr(tm(0))
    High = tm(0)                                          ' tmHeight (no tmExternalLeading, as VB6)
    Column = tm(5)
    If Column < 1 Then Column = 1
End Sub

Public Function TextWide(ByVal Text As String) As Single
    Dim dc As LongLong, p As LongLong, rest As LongLong, n As LongLong, skip As Long, w As Long, most As Long
    dc = Begin()
    p = StrPtr(Text): rest = Len(Text)
    Do While rest > 0
        n = LineUnits(p, rest, skip)
        w = WideOf(dc, p, n, 0)
        If w > most Then most = w
        p = p + (n + skip) * 2: rest = rest - n - skip
    Loop
    If Not mAuto Then Finish
    TextWide = Units.UnitsX(BackX(most))
End Function

Public Function TextHigh(ByVal Text As String) As Single
    Dim dc As LongLong, p As LongLong, rest As LongLong, n As LongLong, skip As Long, lines As Long, high As Long, col As Long
    dc = Begin()
    Measure dc, high, col
    p = StrPtr(Text): rest = Len(Text): lines = 1
    Do While rest > 0
        n = LineUnits(p, rest, skip)
        If skip > 0 Then lines = lines + 1
        p = p + (n + skip) * 2: rest = rest - n - skip
    Loop
    If Not mAuto Then Finish
    TextHigh = Units.UnitsY(BackY(lines * CLngLng(high)))
End Function

' Print: What is the address of the parts, of the list of the items' addresses, and of how many there are (Files.FilesPrint).
Public Sub PrintAll(ByVal What As LongLong)
    Dim few(0 To 63) As LongLong, all As LongLong, codes As LongLong, items As LongLong, count As LongLong, i As LongLong, k As LongLong, p As LongLong
    Dim dc As LongLong, high As Long, col As Long, at As LongLong
    codes = MemLongLong(What): items = MemLongLong(What + 8): count = MemLongLong(What + 16)
    all = ItemTexts(codes, items, count, VarPtr(few(0)))
    On Error GoTo Failed
    Ink
    dc = Begin()
    Measure dc, high, col
    For i = 0 To StrLenB(codes) \ 2 - 1
        p = all + k * 32
        Select Case MemInteger(codes + i * 2)
        Case 118                                          ' v: a value
            PutText dc, MemLongLong(p), MemLongLong(p + 16), high
            k = k + 1
        Case 115                                          ' s: Spc
            at = MemLongLong(p)
            If at > 0 Then mX = mX + BackX(at * col)
            k = k + 1
        Case 116                                          ' t: Tab(n)
            at = MemLongLong(p)
            If at < 1 Then at = 1
            If ColumnAt(col) > at - 1 Then NewLine high
            mX = BackX((at - 1) * col)
            k = k + 1
        Case 122: mX = BackX((Int(ColumnAt(col) / 14) + 1) * 14 * col)  ' z: the next zone
        Case 110: NewLine high                            ' n: the end of the line
        End Select
    Next
    Finish
    ItemsFree all, count
    Exit Sub
Failed:
    ItemsFree all, count
    RaisePending
End Sub

' The column of the pen, to the nearest.
Private Function ColumnAt(ByVal Column As Long) As LongLong
    ColumnAt = Int(PixX(mX) / Column + 0.5)
End Function

Private Sub NewLine(ByVal High As Long)
    LineStart
    mY = BackY(PixY(mY) + High)
End Sub

' N units of text at the pen, line under line.
Private Sub PutText(ByVal Dc As LongLong, ByVal P As LongLong, ByVal N As LongLong, ByVal High As Long)
    Dim part As LongLong, skip As Long, x As Long, y As Long, tabs As Long, h As Long
#If GtkControls Then
    If mEven Then NoteInk GtkPictures.BitsColor(VisualAt(mOwner).OwnFore)
#End If
    x = PixX(mX): y = PixY(mY)
    Do While N > 0
        part = LineUnits(P, N, skip)
        If part > 0 Then
            If mPaper And y > 0 And y + High > mHigh Then VisualAt(mOwner).NextSheet: y = 0
            Measure Dc, h, tabs
            tabs = tabs * 8
            Win32.TabbedTextOutW Dc, x, y, P, part, 1, VarPtr(tabs), 0
            x = x + WideOf(Dc, P, part, x)
        End If
        mX = BackX(x): mY = BackY(y)
        If skip > 0 Then
            NewLine High
            x = PixX(mX): y = PixY(mY)
        End If
        P = P + (part + skip) * 2: N = N - part - skip
    Loop
End Sub
