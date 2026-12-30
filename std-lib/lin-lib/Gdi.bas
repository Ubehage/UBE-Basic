Attribute VB_Name = "Gdi"
' Windows' GDI on bitmaps in memory: the procedures have the names, parameters and meaning of Windows' functions (Win32.bas), and draw the same pixels.
' A handle is a number for an object of a class that extends GdiThing (GdiHandles.bas); the program holds one reference of it. The drawing is in GdiDc.cls, lines
' and shapes as points in GdiPaths.bas, metafiles in GdiPlayer.cls, icons in GdiIcon.cls. GetSysColor's colors: vb6-lang/20-forms.md "Colors".
Option Explicit

Public GdiStockFont As LongLong           ' AddressOf a Function(ByVal Tb As LongPtr, ByVal Number As LongPtr, ByVal Font As LongPtr) As Long that gives 0
                                          ' and puts GetStockObject's font of that number at Font; 0: there are none
Public GdiTouched As Long                 ' 1 when something was drawn on the picture of a window; whoever has seen it makes it 0 again (with AtomicExchange)
Public GdiTouchProc As LongLong           ' the address of a procedure as windows have them, called (with zeros) when GdiTouched becomes 1
Private mDpi As Long                      ' of the screen, its size in pixels
Private mWide As Long
Private mHigh As Long
Private mStock(0 To 19) As LongLong       ' GetStockObject's things, made when first asked for
Private mSysBrush(0 To 30) As LongLong
Private mScrollBrush As LongLong
Private mAppIcon As LongLong
Private mNoMap As LongLong                ' the bitmap of one pixel that a new context draws on

Public Sub GdiScreen(ByVal Dpi As Long, ByVal Wide As Long, ByVal High As Long)
    mWide = Wide: mHigh = High: mDpi = Dpi                    ' (the dpi last: another thread asks for it first)
End Sub

' ---------------------------------------------------------------- handles

Private Function DcAt(ByVal Handle As LongLong) As GdiDc
    Dim t As GdiThing
    Set t = ThingAt(Handle)
    If Not t Is Nothing Then If t.Kind = 3 Then Set DcAt = t
End Function

Private Function RegionAt(ByVal Handle As LongLong) As GdiRegion
    Dim t As GdiThing
    Set t = ThingAt(Handle)
    If Not t Is Nothing Then If t.Kind = 8 Then Set RegionAt = t
End Function

' A brush's handle, or a system color's number + 1.
Private Function BrushAt(ByVal Handle As LongLong) As GdiBrush
    Dim t As GdiThing
    If Handle > 0 And Handle <= 31 Then Handle = GetSysColorBrush(Handle - 1)
    Set t = ThingAt(Handle)
    If Not t Is Nothing Then If t.Kind = 2 Then Set BrushAt = t
End Function

' The program gives a handle back; objects of a kind from First to Last. What is selected somewhere stays there.
Private Function LetGo(ByVal Handle As LongLong, ByVal First As Long, ByVal Last As Long) As Long
    Dim t As GdiThing
    Set t = ThingAt(Handle)
    If t Is Nothing Then Exit Function
    If t.Kind < First Or t.Kind > Last Then Exit Function
    If t.Lasting Then LetGo = 1 Else LetGo = IIf(DropHandle(Handle), 1, 0)
End Function

' Of something that many threads may make at once, all use the first.
Private Function KeepOne(ByRef Place As LongLong, ByVal T As GdiThing) As LongLong
    T.Lasting = True
    KeepOne = GdiHandle(T)
    If AtomicCompareExchange(Place, KeepOne, 0) <> 0 Then
        DropHandle KeepOne
        KeepOne = Place
    End If
End Function

Public Function StockPen(ByVal I As Long) As GdiPen
    Set StockPen = ThingAt(GetStockObject(I))
End Function

Public Function StockBrush(ByVal I As Long) As GdiBrush
    Set StockBrush = ThingAt(GetStockObject(I))
End Function

Public Function GetStockObject(ByVal i As Long) As LongPtr
    Dim b As GdiBrush, p As GdiPen, r As LongLong
    If i < 0 Or i > 19 Then Exit Function
    If mStock(i) <> 0 Then GetStockObject = mStock(i): Exit Function
    Select Case i
    Case 0 To 5, 18                                    ' WHITE_BRUSH ... HOLLOW_BRUSH, DC_BRUSH
        Set b = New GdiBrush
        If i = 5 Then
            b.Take 1, 0, 0
        ElseIf i = 18 Then
            b.Take 0, &HFFFFFF, 0
        Else
            b.Take 0, Choose(i + 1, &HFFFFFF, &HC0C0C0, &H808080, &H404040, 0), 0
        End If
        GetStockObject = KeepOne(mStock(i), b)
    Case 6 To 8, 19                                    ' WHITE_PEN, BLACK_PEN, NULL_PEN, DC_PEN
        Set p = New GdiPen
        p.Take IIf(i = 8, 5, 0), 0, IIf(i = 6, &HFFFFFF, 0)
        GetStockObject = KeepOne(mStock(i), p)
    Case 10 To 14, 16, 17
        If GdiStockFont <> 0 Then
            ObjDefault GdiStockFont, i, VarPtr(r)
            GetStockObject = r
        End If
    End Select
End Function

Public Function DeleteObject(ByVal ho As LongPtr) As Long
    DeleteObject = LetGo(ho, 1, 8)
End Function

Public Function DeleteDC(ByVal hDC As LongPtr) As Long
    DeleteDC = LetGo(hDC, 3, 3)
End Function

Public Function DestroyIcon(ByVal hIcon As LongPtr) As Long
    DestroyIcon = LetGo(hIcon, 20, 20)
End Function

' ---------------------------------------------------------------- metafiles

Private Function MetaAt(ByVal Handle As LongLong, ByVal Kind As Long) As GdiMeta
    Dim t As GdiThing
    Set t = ThingAt(Handle)
    If Not t Is Nothing Then If t.Kind = Kind Then Set MetaAt = t
End Function

' The bytes of an old metafile, without the 22 that go before it in a file.
Public Function SetMetaFileBitsEx(ByVal cbBuffer As Long, ByVal lpData As LongPtr) As LongPtr
    Dim m As GdiMeta
    Set m = New GdiMeta
    If m.Take(lpData, cbBuffer, False) Then SetMetaFileBitsEx = GdiHandle(m)
End Function

Public Function PlayMetaFile(ByVal hDC As LongPtr, ByVal hmf As LongPtr) As Long
    Dim d As GdiDc, m As GdiMeta, p As GdiPlayer
    Set d = DcAt(hDC): Set m = MetaAt(hmf, 9)
    If d Is Nothing Or m Is Nothing Then Exit Function
    Set p = New GdiPlayer
    p.PlayOld hDC, d, m
    PlayMetaFile = 1
End Function

Public Function SetEnhMetaFileBits(ByVal nSize As Long, ByVal pb As LongPtr) As LongPtr
    Dim m As GdiMeta
    Set m = New GdiMeta
    If m.Take(pb, nSize, True) Then SetEnhMetaFileBits = GdiHandle(m)
End Function

Public Function PlayEnhMetaFile(ByVal hDC As LongPtr, ByVal hmf As LongPtr, ByVal lprect As LongPtr) As Long
    Dim d As GdiDc, m As GdiMeta, p As GdiPlayer
    Set d = DcAt(hDC): Set m = MetaAt(hmf, 13)
    If d Is Nothing Or m Is Nothing Or lprect = 0 Then Exit Function
    Set p = New GdiPlayer
    p.PlayNew hDC, d, m, lprect
    PlayEnhMetaFile = 1
End Function

Public Function DeleteMetaFile(ByVal hmf As LongPtr) As Long
    DeleteMetaFile = LetGo(hmf, 9, 9)
End Function

Public Function DeleteEnhMetaFile(ByVal hmf As LongPtr) As Long
    DeleteEnhMetaFile = LetGo(hmf, 13, 13)
End Function

' ---------------------------------------------------------------- device contexts

Public Function CreateCompatibleDC(ByVal hDC As LongPtr) As LongPtr
    Dim d As GdiDc, b As GdiBitmap
    If hDC <> 0 Then If DcAt(hDC) Is Nothing Then Exit Function
    If mNoMap = 0 Then
        Set b = New GdiBitmap
        b.Make 1, 1, 1, False, 2
        KeepOne mNoMap, b
    End If
    Set d = New GdiDc
    d.UseBitmap ThingAt(mNoMap)
    CreateCompatibleDC = GdiHandle(d)
End Function

' A context that draws into a part of a bitmap: a window inside the picture of its top window. 0, 0 is at OrgX, OrgY; Rects: Count RECTs in the
' bitmap's coordinates, all that may be drawn on.
Public Function GdiWindowDc(ByVal Bitmap As LongPtr, ByVal OrgX As Long, ByVal OrgY As Long, ByVal Rects As LongPtr, ByVal Count As Long) As LongPtr
    Dim d As GdiDc
    Set d = New GdiDc
    GdiWindowDc = GdiHandle(d)
    GdiSetArea GdiWindowDc, Bitmap, OrgX, OrgY, Rects, Count
End Function

' The same for a context that there is already: what is selected stays.
Public Sub GdiSetArea(ByVal Dc As LongPtr, ByVal Bitmap As LongPtr, ByVal OrgX As Long, ByVal OrgY As Long, ByVal Rects As LongPtr, ByVal Count As Long)
    Dim d As GdiDc, m As GdiBitmap
    Set d = DcAt(Dc)
    Set m = MapAt(Bitmap)
    If d Is Nothing Or m Is Nothing Then Exit Sub
    d.UseArea m, OrgX, OrgY, Rects, Count
End Sub

' What was drawn on a bitmap since the last time (left, top, right, bottom). False: nothing.
Public Function GdiDirty(ByVal Bitmap As LongPtr, R() As Long) As Boolean
    Dim m As GdiBitmap
    Set m = MapAt(Bitmap)
    If Not m Is Nothing Then GdiDirty = m.Dirty(R, True)
End Function

' The same, but it is not forgotten. For another thread than the one that draws.
Public Function GdiPeek(ByVal Bitmap As LongPtr, R() As Long) As Boolean
    Dim m As GdiBitmap
    Set m = MapAt(Bitmap)
    If Not m Is Nothing Then GdiPeek = m.Dirty(R, False)
End Function

' Somebody else wrote pixels.
Public Sub GdiMark(ByVal Bitmap As LongPtr, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Dim m As GdiBitmap
    Set m = MapAt(Bitmap)
    If Not m Is Nothing Then m.Touch X1, Y1, X2, Y2
End Sub

Public Sub SheetTouched()
    If AtomicExchange(GdiTouched, 1) = 0 And GdiTouchProc <> 0 Then Win32.CallWindowProcW GdiTouchProc, 0, 0, 0, 0
End Sub

Private Function MapAt(ByVal Handle As LongLong) As GdiBitmap
    Dim t As GdiThing
    Set t = ThingAt(Handle)
    If Not t Is Nothing Then If t.Kind = 7 Then Set MapAt = t
End Function

Public Function SaveDC(ByVal hDC As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If Not d Is Nothing Then SaveDC = d.Save()
End Function

Public Function RestoreDC(ByVal hDC As LongPtr, ByVal nSavedDC As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If Not d Is Nothing Then If d.Restore(nSavedDC) Then RestoreDC = 1
End Function

Public Function SelectObject(ByVal hDC As LongPtr, ByVal h As LongPtr) As LongPtr
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or h = 0 Then Exit Function
    SelectObject = d.Pick(ThingAt(h))
End Function

Public Function GetDeviceCaps(ByVal hDC As LongPtr, ByVal index As Long) As Long
    Dim d As GdiDc, v As Long
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    If Not d.Cap(index, v) Then v = ScreenCaps(index)
    GetDeviceCaps = v
End Function

Public Function ScreenCaps(ByVal index As Long) As Long
    If mDpi = 0 Then GdiScreen 96, 1024, 768
    Select Case index
    Case 2: ScreenCaps = 1                          ' TECHNOLOGY: DT_RASDISPLAY
    Case 4: ScreenCaps = Int(mWide * 25.4 / mDpi + 0.5)           ' HORZSIZE, VERTSIZE in millimeters
    Case 6: ScreenCaps = Int(mHigh * 25.4 / mDpi + 0.5)
    Case 8, 118: ScreenCaps = mWide                 ' HORZRES, DESKTOPHORZRES
    Case 10, 117: ScreenCaps = mHigh
    Case 12: ScreenCaps = 32                        ' BITSPIXEL
    Case 14: ScreenCaps = 1                         ' PLANES
    Case 16, 18: ScreenCaps = -1                    ' NUMBRUSHES, NUMPENS
    Case 24: ScreenCaps = -1                        ' NUMCOLORS
    Case 28: ScreenCaps = 511                       ' CURVECAPS
    Case 30: ScreenCaps = 254                       ' LINECAPS
    Case 32: ScreenCaps = 255                       ' POLYGONALCAPS
    Case 34: ScreenCaps = 30847                     ' TEXTCAPS
    Case 36: ScreenCaps = 1                         ' CLIPCAPS
    Case 38: ScreenCaps = 32409                     ' RASTERCAPS
    Case 40, 42: ScreenCaps = 36                    ' ASPECTX, ASPECTY
    Case 44: ScreenCaps = 51                        ' ASPECTXY
    Case 88, 90: ScreenCaps = mDpi                  ' LOGPIXELSX, LOGPIXELSY
    Case 116: ScreenCaps = 60                       ' VREFRESH
    Case 120: ScreenCaps = 255                      ' SHADEBLENDCAPS
    Case 121: ScreenCaps = 2                        ' COLORMGMTCAPS
    End Select
End Function

Public Function SetTextColor(ByVal hDC As LongPtr, ByVal color As Long) As Long
    Dim d As GdiDc
    SetTextColor = -1
    Set d = DcAt(hDC)
    If Not d Is Nothing Then SetTextColor = d.Fore: d.Fore = color
End Function

Public Function SetBkColor(ByVal hDC As LongPtr, ByVal color As Long) As Long
    Dim d As GdiDc
    SetBkColor = -1
    Set d = DcAt(hDC)
    If Not d Is Nothing Then SetBkColor = d.Back: d.Back = color
End Function

Public Function SetBkMode(ByVal hDC As LongPtr, ByVal mode As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or mode < 1 Or mode > 2 Then Exit Function
    SetBkMode = d.Mode: d.Mode = mode
End Function

' TA_RIGHT 2, TA_CENTER 6, TA_BOTTOM 8, TA_BASELINE 24: what of the text TextOut puts at its x and y. TA_RTLREADING 256: lines go from right to left.
Public Function SetTextAlign(ByVal hDC As LongPtr, ByVal align As Long) As Long
    Dim d As GdiDc
    SetTextAlign = -1
    Set d = DcAt(hDC)
    If Not d Is Nothing Then SetTextAlign = d.Align: d.Align = align
End Function

Public Function GetTextAlign(ByVal hDC As LongPtr) As Long
    Dim d As GdiDc
    GetTextAlign = -1
    Set d = DcAt(hDC)
    If Not d Is Nothing Then GetTextAlign = d.Align
End Function

Public Function SetROP2(ByVal hDC As LongPtr, ByVal rop2 As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or rop2 < 1 Or rop2 > 16 Then Exit Function
    SetROP2 = d.Rop: d.Rop = rop2
End Function

Public Function SetStretchBltMode(ByVal hDC As LongPtr, ByVal mode As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or mode < 1 Or mode > 4 Then Exit Function
    SetStretchBltMode = d.Stretch: d.Stretch = mode
End Function

Public Function SetPolyFillMode(ByVal hDC As LongPtr, ByVal mode As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or mode < 1 Or mode > 2 Then Exit Function
    SetPolyFillMode = d.FillMode: d.FillMode = mode
End Function

Public Function SetMapMode(ByVal hDC As LongPtr, ByVal iMode As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or iMode < 1 Or iMode > 8 Then Exit Function
    SetMapMode = d.MapMode: d.MapMode = iMode
End Function

Private Sub GivePoint(ByVal P As LongLong, ByVal X As Long, ByVal Y As Long)
    If P <> 0 Then MemLong(P) = X: MemLong(P + 4) = Y
End Sub

Public Function SetViewportOrgEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.ViewOrigin x, y
    GivePoint lppt, x, y
    SetViewportOrgEx = 1
End Function

Public Function SetViewportExtEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpsz As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.ViewSize x, y
    GivePoint lpsz, x, y
    SetViewportExtEx = 1
End Function

Public Function SetWindowOrgEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.WindowOrigin x, y
    GivePoint lppt, x, y
    SetWindowOrgEx = 1
End Function

Public Function SetWindowExtEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpsz As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.WindowSize x, y
    GivePoint lpsz, x, y
    SetWindowExtEx = 1
End Function

Public Function SetBrushOrgEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.BrushOrigin x, y
    GivePoint lppt, x, y
    SetBrushOrgEx = 1
End Function

Public Function LPtoDP(ByVal hDC As LongPtr, ByVal lppt As LongPtr, ByVal c As Long) As Long
    Dim d As GdiDc, i As Long
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    For i = 1 To c
        MemLong(lppt) = d.ToX(MemLong(lppt)): MemLong(lppt + 4) = d.ToY(MemLong(lppt + 4))
        lppt = lppt + 8
    Next
    LPtoDP = 1
End Function

' ---------------------------------------------------------------- pens, brushes, bitmaps

Public Function CreatePen(ByVal iStyle As Long, ByVal cWidth As Long, ByVal color As Long) As LongPtr
    Dim p As GdiPen
    Set p = New GdiPen
    p.Take iStyle, cWidth, color
    CreatePen = GdiHandle(p)
End Function

Public Function CreateSolidBrush(ByVal color As Long) As LongPtr
    Dim b As GdiBrush
    Set b = New GdiBrush
    b.Take 0, color, 0
    CreateSolidBrush = GdiHandle(b)
End Function

Public Function CreateHatchBrush(ByVal iHatch As Long, ByVal color As Long) As LongPtr
    Dim b As GdiBrush
    If iHatch < 0 Or iHatch > 5 Then Exit Function
    Set b = New GdiBrush
    b.Take 2, color, iHatch
    CreateHatchBrush = GdiHandle(b)
End Function

Public Function CreatePatternBrush(ByVal hbm As LongPtr) As LongPtr
    Dim b As GdiBrush, m As GdiBitmap
    Set m = MapAt(hbm)
    If m Is Nothing Then Exit Function
    Set b = New GdiBrush
    b.TakePattern m
    CreatePatternBrush = GdiHandle(b)
End Function

Public Function CreateBitmap(ByVal nWidth As Long, ByVal nHeight As Long, ByVal nPlanes As Long, ByVal nBitCount As Long, _
    ByVal lpBits As LongPtr) As LongPtr
    Dim m As GdiBitmap
    nBitCount = nBitCount * nPlanes
    If nWidth <= 0 Or nHeight <= 0 Then Exit Function
    Select Case nBitCount
    Case 1, 4, 8, 16, 24, 32
    Case Else: Exit Function
    End Select
    Set m = New GdiBitmap
    If Not m.Make(nWidth, nHeight, nBitCount, False, 2) Then Exit Function
    If lpBits <> 0 Then MemCopy m.Memory, lpBits, m.Stride * nHeight
    CreateBitmap = GdiHandle(m)
End Function

Public Function CreateDIBSection(ByVal hDC As LongPtr, ByVal pbmi As LongPtr, ByVal usage As Long, ByVal ppvBits As LongPtr, ByVal hSection As LongPtr, _
    ByVal offset As Long) As LongPtr
    Dim m As GdiBitmap, wide As Long, high As Long, bits As Long, how As Long, n As Long
    If ppvBits <> 0 Then MemLongLong(ppvBits) = 0
    If pbmi = 0 Then Exit Function
    wide = MemLong(pbmi + 4): high = MemLong(pbmi + 8): bits = MemInteger(pbmi + 14): how = MemLong(pbmi + 16)
    If wide <= 0 Or high = 0 Or high = -2147483648# Then Exit Function
    Select Case bits
    Case 1, 4, 8: If how <> 0 Then Exit Function
    Case 16, 32: If how <> 0 And how <> 3 Then Exit Function             ' BI_BITFIELDS
    Case 24: If how <> 0 Then Exit Function
    Case Else: Exit Function
    End Select
    Set m = New GdiBitmap
    If Not m.Make(wide, Abs(high), bits, high > 0, 4) Then Exit Function
    If bits <= 8 Then
        n = MemLong(pbmi + 32)
        If n <= 0 Or n > 2 ^ bits Then n = 2 ^ bits
        m.TakeColors pbmi + MemLong(pbmi), n
    ElseIf bits = 16 And how = 3 Then
        m.SixGreen = MemLong(pbmi + 44) = &H7E0
    End If
    If ppvBits <> 0 Then MemLongLong(ppvBits) = m.Memory
    CreateDIBSection = GdiHandle(m)
End Function

' ---------------------------------------------------------------- the system's colors

Public Function GetSysColor(ByVal nIndex As Long) As Long
    If nIndex < 0 Or nIndex > 30 Then Exit Function
    GetSysColor = Choose(nIndex + 1, &HC8C8C8, 0, &HD1B499, &HDBCDBF, &HF0F0F0, &HFFFFFF, &H646464, 0, 0, 0, &HB4B4B4, &HFCF7F4, &HABABAB, _
        &HD77800, &HFFFFFF, _
        &HF0F0F0, &HA0A0A0, &H6D6D6D, 0, 0, &HFFFFFF, &H696969, &HE3E3E3, 0, &HE1FFFF, 0, &HCC6600, &HEAD1B9, &HF2E4D7, &HFF9933, &HF0F0F0)
End Function

Public Function GetSysColorBrush(ByVal nIndex As Long) As LongPtr
    Dim b As GdiBrush
    If nIndex < 0 Or nIndex > 30 Then Exit Function
    If mSysBrush(nIndex) <> 0 Then GetSysColorBrush = mSysBrush(nIndex): Exit Function
    Set b = New GdiBrush
    b.Take 0, GetSysColor(nIndex), 0
    GetSysColorBrush = KeepOne(mSysBrush(nIndex), b)
End Function

' The brush of a scroll bar's track: every second pixel is white.
Public Function ScrollBrush() As LongPtr
    Dim b As GdiBrush, m As GdiBitmap, i As Long
    If mScrollBrush = 0 Then
        Set m = New GdiBitmap
        m.Make 2, 2, 32, False, 4
        For i = 0 To 3: MemLong(m.Memory + i * 4) = Swapped(GetSysColor(IIf(i = 1 Or i = 2, 20, 15))): Next
        Set b = New GdiBrush
        b.TakePattern m
        KeepOne mScrollBrush, b
    End If
    ScrollBrush = mScrollBrush
End Function

' Blue and red change places: GDI's colors have red lowest, pixels blue.
' A color of the program without its top byte. An odd one names a place in a palette, which is black.
Public Function PlainColor(ByVal Color As Long) As Long
    If (Color And &H1000000) = 0 Then PlainColor = Color And &HFFFFFF
End Function

Public Function Swapped(ByVal Color As Long) As Long
    Swapped = (Color And 255) * 65536 Or (Color And 65280) Or (Color \ 65536 And 255)
End Function

' ---------------------------------------------------------------- lines and shapes

Public Function MoveToEx(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.MoveTo x, y
    GivePoint lppt, x, y
    MoveToEx = 1
End Function

Public Function LineTo(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.LineTo x, y
    LineTo = 1
End Function

Public Function Rectangle(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.Rectangle left, top, right, bottom
    Rectangle = 1
End Function

Public Function RoundRect(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long, _
    ByVal width As Long, ByVal height As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.RoundRect left, top, right, bottom, width, height
    RoundRect = 1
End Function

Public Function Ellipse(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.Ellipse left, top, right, bottom
    Ellipse = 1
End Function

Public Function Arc(ByVal hDC As LongPtr, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, _
    ByVal x3 As Long, ByVal y3 As Long, ByVal x4 As Long, ByVal y4 As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.Arc x1, y1, x2, y2, x3, y3, x4, y4, 0
    Arc = 1
End Function

Public Function Pie(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long, _
    ByVal xr1 As Long, ByVal yr1 As Long, ByVal xr2 As Long, ByVal yr2 As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.Arc left, top, right, bottom, xr1, yr1, xr2, yr2, 1
    Pie = 1
End Function

Public Function Chord(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long, _
    ByVal xr1 As Long, ByVal yr1 As Long, ByVal xr2 As Long, ByVal yr2 As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    d.Arc left, top, right, bottom, xr1, yr1, xr2, yr2, 2
    Chord = 1
End Function

Public Function Polygon(ByVal hDC As LongPtr, ByVal apt As LongPtr, ByVal cpt As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or cpt < 2 Then Exit Function
    d.Poly apt, cpt, True, False
    Polygon = 1
End Function

Public Function Polyline(ByVal hDC As LongPtr, ByVal apt As LongPtr, ByVal cpt As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If d Is Nothing Or cpt < 2 Then Exit Function
    d.Poly apt, cpt, False, False
    Polyline = 1
End Function

Public Function GetPixel(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
    Dim d As GdiDc
    GetPixel = -1
    Set d = DcAt(hDC)
    If Not d Is Nothing Then GetPixel = d.PixelAt(x, y)
End Function

Public Function SetPixel(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal color As Long) As Long
    Dim d As GdiDc
    SetPixel = -1
    Set d = DcAt(hDC)
    If Not d Is Nothing Then d.SetPixel x, y, color: SetPixel = color
End Function

' ---------------------------------------------------------------- boxes

Public Function FillRect(ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal hbr As LongPtr) As Long
    Dim d As GdiDc, b As GdiBrush
    Set d = DcAt(hDC)
    Set b = BrushAt(hbr)
    If d Is Nothing Or b Is Nothing Then Exit Function
    d.FillBox MemLong(lprc), MemLong(lprc + 4), MemLong(lprc + 8), MemLong(lprc + 12), b
    FillRect = 1
End Function

Public Function FrameRect(ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal hbr As LongPtr) As Long
    Dim d As GdiDc, b As GdiBrush, l As Long, t As Long, r As Long, e As Long
    Set d = DcAt(hDC)
    Set b = BrushAt(hbr)
    If d Is Nothing Or b Is Nothing Then Exit Function
    l = MemLong(lprc): t = MemLong(lprc + 4): r = MemLong(lprc + 8): e = MemLong(lprc + 12)
    If r < l Or e < t Then Exit Function
    FrameRect = 1
    d.FillBox l, t, r, t + 1, b
    d.FillBox l, e - 1, r, e, b
    d.FillBox l, t + 1, l + 1, e - 1, b
    d.FillBox r - 1, t + 1, r, e - 1, b
End Function

Public Function DrawFocusRect(ByVal hDC As LongPtr, ByVal lprc As LongPtr) As Long
    Dim d As GdiDc, l As Long, t As Long, r As Long, b As Long
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    l = MemLong(lprc): t = MemLong(lprc + 4): r = MemLong(lprc + 8): b = MemLong(lprc + 12)
    If l > r Or t > b Then Exit Function
    d.FocusFrame l, t, r, b
    DrawFocusRect = 1
End Function

' The edge's two lines (EDGE_...: 1 raised and 2 sunken outside, 4 and 8 inside) at the sides that grfFlags names (BF_LEFT 1, TOP 2, RIGHT 4, BOTTOM 8), and the
' middle.
Public Function DrawEdge(ByVal hDC As LongPtr, ByVal qrc As LongPtr, ByVal edge As Long, ByVal grfFlags As Long) As Long
    Dim d As GdiDc, r(0 To 3) As Long, i As Long, light As Long, dark As Long, part As Long
    Set d = DcAt(hDC)
    If d Is Nothing Then Exit Function
    For i = 0 To 3: r(i) = MemLong(qrc + i * 4): Next
    For i = 0 To 1
        part = (edge \ 4 ^ i) And 3
        If part <> 0 Then
            If part = 3 And (grfFlags And (16384 Or 32768)) = 0 Then Exit Function        ' (both: neither)
            light = EdgeColor(part, i, grfFlags, True): dark = EdgeColor(part, i, grfFlags, False)
            EdgeLines d, r, grfFlags, light, dark
        End If
    Next
    If (grfFlags And 2048) <> 0 Then d.FillColor r(0), r(1), r(2), r(3), GetSysColor(IIf((grfFlags And 32768) <> 0, 5, 15))      ' BF_MIDDLE, BF_MONO
    If (grfFlags And 8192) <> 0 Then                   ' BF_ADJUST
        For i = 0 To 3: MemLong(qrc + i * 4) = r(i): Next
    End If
    If (grfFlags And 2063) <> 0 Or (edge And 15) = 0 Then DrawEdge = 1
End Function

' The system color for the left and upper sides (Light) or the others. Inner: 0 the outer line, 1 the inner one.
Private Function EdgeColor(ByVal Part As Long, ByVal Inner As Long, ByVal Flags As Long, ByVal Light As Boolean) As Long
    If (Flags And 32768) <> 0 Then
        EdgeColor = IIf(Inner = 0, 6, 5)                                                         ' BF_MONO
    ElseIf (Flags And 16384) <> 0 Then
        EdgeColor = IIf(Inner = 0, 16, 15)                                                       ' BF_FLAT
    ElseIf Part = 1 Then
        If Light Then
            EdgeColor = IIf((Inner = 0) = ((Flags And 4096) <> 0), 20, 22)                       ' (BF_SOFT)
        Else
            EdgeColor = IIf(Inner = 0, 21, 16)
        End If
    ElseIf Light Then
        EdgeColor = IIf((Inner = 0) = ((Flags And 4096) <> 0), 21, 16)
    Else
        EdgeColor = IIf(Inner = 0, 20, 22)
    End If
End Function

Private Sub EdgeLines(ByVal D As GdiDc, R() As Long, ByVal Sides As Long, ByVal Light As Long, ByVal Dark As Long)
    Light = GetSysColor(Light): Dark = GetSysColor(Dark)
    If (Sides And 4) <> 0 Then D.FillColor R(2) - 1, R(1), R(2), R(3), Dark: R(2) = R(2) - 1
    If (Sides And 8) <> 0 Then D.FillColor R(0), R(3) - 1, R(2), R(3), Dark: R(3) = R(3) - 1
    If (Sides And 1) <> 0 Then D.FillColor R(0), R(1), R(0) + 1, R(3), Light: R(0) = R(0) + 1
    If (Sides And 2) <> 0 Then D.FillColor R(0), R(1), R(2), R(1) + 1, Light: R(1) = R(1) + 1
End Sub

' ---------------------------------------------------------------- copying

Public Function BitBlt(ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal hdcSrc As LongPtr, _
    ByVal x1 As Long, ByVal y1 As Long, ByVal rop As Long) As Long
    BitBlt = StretchBlt(hDC, x, y, cx, cy, hdcSrc, x1, y1, cx, cy, rop)
End Function

Public Function StretchBlt(ByVal hdcDest As LongPtr, ByVal xDest As Long, ByVal yDest As Long, ByVal wDest As Long, ByVal hDest As Long, _
    ByVal hdcSrc As LongPtr, ByVal xSrc As Long, ByVal ySrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal rop As Long) As Long
    Dim d As GdiDc, s As GdiDc, code As Long
    Set d = DcAt(hdcDest)
    If d Is Nothing Then Exit Function
    code = (rop \ 65536) And 255
    d.ToBox xDest, yDest, wDest, hDest
    If d.UsesSource(code) Then
        Set s = DcAt(hdcSrc)
        If s Is Nothing Then Exit Function
        s.ToBox xSrc, ySrc, wSrc, hSrc
        d.Blit xDest, yDest, wDest, hDest, s, xSrc, ySrc, wSrc, hSrc, code
    Else
        d.PatternBox xDest, yDest, wDest, hDest, code
    End If
    StretchBlt = 1
End Function

' ftn: BLENDFUNCTION: the operation (0), flags (0), the alpha of the whole, 1 when the pixels have their own.
Public Function GdiAlphaBlend(ByVal hdcDest As LongPtr, ByVal xoriginDest As Long, ByVal yoriginDest As Long, ByVal wDest As Long, ByVal hDest As Long, _
    ByVal hdcSrc As LongPtr, ByVal xoriginSrc As Long, ByVal yoriginSrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal ftn As Long) As Long
    Dim d As GdiDc, s As GdiDc
    Set d = DcAt(hdcDest): Set s = DcAt(hdcSrc)
    If d Is Nothing Or s Is Nothing Or (ftn And 65535) <> 0 Then Exit Function
    d.ToBox xoriginDest, yoriginDest, wDest, hDest
    s.ToBox xoriginSrc, yoriginSrc, wSrc, hSrc
    If d.Blend(xoriginDest, yoriginDest, wDest, hDest, s, xoriginSrc, yoriginSrc, wSrc, hSrc, (ftn \ 65536) And 255, _
        (ftn And &H1000000) <> 0) Then GdiAlphaBlend = 1
End Function

Public Function GdiFlush() As Long
    GdiFlush = 1
End Function

' ---------------------------------------------------------------- icons and cursors

Private Function IconAt(ByVal Handle As LongLong) As GdiIcon
    Dim t As GdiThing
    Set t = ThingAt(Handle)
    If Not t Is Nothing Then If t.Kind = 20 Then Set IconAt = t
End Function

Public Function CreateIconFromResourceEx(ByVal presbits As LongPtr, ByVal dwResSize As Long, ByVal fIcon As Long, ByVal dwVer As Long, _
    ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal Flags As Long) As LongPtr
    Dim i As GdiIcon
    If (Flags And 64) <> 0 Then                                              ' LR_DEFAULTSIZE
        If cxDesired = 0 Then cxDesired = 32
        If cyDesired = 0 Then cyDesired = 32
    End If
    Set i = New GdiIcon
    If i.Take(presbits, dwResSize, fIcon = 0, cxDesired, cyDesired) Then CreateIconFromResourceEx = GdiHandle(i)
End Function

Public Function DrawIconEx(ByVal hDC As LongPtr, ByVal xLeft As Long, ByVal yTop As Long, ByVal hIcon As LongPtr, ByVal cxWidth As Long, _
    ByVal cyWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As LongPtr, ByVal diFlags As Long) As Long
    Dim d As GdiDc, i As GdiIcon
    Set d = DcAt(hDC): Set i = IconAt(hIcon)
    If d Is Nothing Or i Is Nothing Then Exit Function
    If cxWidth = 0 Then cxWidth = IIf((diFlags And 8) <> 0, 32, i.Wide)      ' DI_DEFAULTSIZE
    If cyWidth = 0 Then cyWidth = IIf((diFlags And 8) <> 0, 32, i.High)
    d.ToBox xLeft, yTop, cxWidth, cyWidth
    i.Draw d, xLeft, yTop, cxWidth, cyWidth, BrushAt(hbrFlickerFreeDraw), diFlags And 3
    DrawIconEx = 1
End Function

' The icon for a window without one of its own, whatever name is asked: the program's, or a small window.
Public Function LoadIconW(ByVal hInstance As LongPtr, ByVal lpIconName As LongPtr) As LongPtr
    Dim i As GdiIcon, p(0 To 1023) As Long, x As Long, y As Long, c As Long
    If mAppIcon = 0 Then
        Set i = FromResources()
        If Not i Is Nothing Then KeepOne mAppIcon, i
    End If
    If mAppIcon = 0 Then
        For y = 4 To 27
            For x = 2 To 29
                c = &HFFFFFFFF                                               ' white, blue at the top, gray around it
                If y < 10 Then c = &HFF3C78D8
                If x = 2 Or x = 29 Or y = 4 Or y = 27 Then c = &HFF505050
                If y = 7 And x >= 22 And x <= 27 And x Mod 2 = 0 Then c = &HFFFFFFFF
                p(y * 32 + x) = c
            Next
        Next
        Set i = New GdiIcon
        i.TakeRaster VarPtr(p(0)), 32, 32
        KeepOne mAppIcon, i
    End If
    LoadIconW = mAppIcon
End Function

' The program's icon (number 1 of its resources), the image nearest to the usual size; Nothing when it has none.
Private Function FromResources() As GdiIcon
    Dim kind As ResourceKey, id As ResourceKey, p As LongLong, size As LongLong, k As Long, n As Long, want As Long, wide As Long, best As Long, far As Long
    NumberKey 14, kind                                                       ' RT_GROUP_ICON
    NumberKey 1, id
    p = ResourceAt(kind, id, size)
    If p = 0 Or size < 20 Then Exit Function
    want = Win32.GetSystemMetrics(11)
    n = MemInteger(p + 4)
    If 6 + n * 14 > size Then Exit Function
    far = 1000
    For k = 0 To n - 1
        wide = MemByte(p + 6 + k * 14)
        If wide = 0 Then wide = 256
        If Abs(wide - want) < far Then far = Abs(wide - want): best = MemInteger(p + 6 + k * 14 + 12) And 65535
    Next
    NumberKey 3, kind                                                        ' RT_ICON
    NumberKey best, id
    p = ResourceAt(kind, id, size)
    Set FromResources = New GdiIcon
    If Not FromResources.Take(p, size, False, want, want) Then Set FromResources = Nothing
End Function

Public Sub IconMeasure(ByVal Icon As LongPtr, ByRef W As Long, ByRef H As Long)
    Dim i As GdiIcon
    Set i = IconAt(Icon)
    If Not i Is Nothing Then W = i.Wide: H = i.High
End Sub

' The place of an icon or cursor that points, when it is drawn Size pixels wide and high (0: its own size); without one the middle.
Public Sub IconSpot(ByVal Icon As LongPtr, ByVal Size As Long, ByRef X As Long, ByRef Y As Long)
    Dim i As GdiIcon
    Set i = IconAt(Icon)
    If Not i Is Nothing Then i.Spot Size, X, Y
End Sub

' ---------------------------------------------------------------- regions

Public Function CreateRectRgn(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As LongPtr
    Dim r As GdiRegion, t As Long
    If X1 > X2 Then t = X1: X1 = X2: X2 = t
    If Y1 > Y2 Then t = Y1: Y1 = Y2: Y2 = t
    Set r = New GdiRegion
    r.TakeBox X1, Y1, X2, Y2
    CreateRectRgn = GdiHandle(r)
End Function

Public Function CombineRgn(ByVal hrgnDest As LongPtr, ByVal hrgnSrc1 As LongPtr, ByVal hrgnSrc2 As LongPtr, ByVal nMode As Long) As Long
    Dim d As GdiRegion, a As GdiRegion, b As GdiRegion
    Set d = RegionAt(hrgnDest): Set a = RegionAt(hrgnSrc1): Set b = RegionAt(hrgnSrc2)
    If d Is Nothing Or a Is Nothing Or nMode < 1 Or nMode > 5 Then Exit Function
    If b Is Nothing And nMode <> 5 Then Exit Function
    CombineRgn = d.Combine(a, b, nMode)
End Function

' The rectangles of a region, four Longs each (left, top, right, bottom) from R(0) on. Gives how many there are.
Public Function GdiRegionRects(ByVal Region As LongPtr, R() As Long) As Long
    Dim a As GdiRegion, l As GdiRects
    Set a = RegionAt(Region)
    If a Is Nothing Then Exit Function
    a.Give l
    GdiRegionRects = l.Count
    If l.Count = 0 Then Exit Function
    ReDim R(0 To l.Count * 4 - 1)
    MemCopy VarPtr(R(0)), l.At, l.Count * 16^
End Function

Public Function IntersectClipRect(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If Not d Is Nothing Then IntersectClipRect = d.ClipBox(left, top, right, bottom, 1)
End Function

Public Function ExcludeClipRect(ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If Not d Is Nothing Then ExcludeClipRect = d.ClipBox(left, top, right, bottom, 4)
End Function

Public Function SelectClipRgn(ByVal hDC As LongPtr, ByVal hrgn As LongPtr) As Long
    Dim d As GdiDc
    Set d = DcAt(hDC)
    If Not d Is Nothing Then SelectClipRgn = d.ClipTo(RegionAt(hrgn), 5)
End Function

' ---------------------------------------------------------------- for the text part

' The font's object; it stays usable when the program deletes a font that is selected.
Public Function DcFontThing(ByVal Dc As LongPtr) As GdiThing
    Dim d As GdiDc
    Set d = DcAt(Dc)
    If Not d Is Nothing Then Set DcFontThing = d.Font
End Function

' Its handle, 0 when that is no longer valid.
Public Function DcFont(ByVal Dc As LongPtr) As LongPtr
    Dim f As GdiThing
    Set f = DcFontThing(Dc)
    If Not f Is Nothing Then If Not ThingAt(f.Handle) Is Nothing Then DcFont = f.Handle
End Function

' The text's color, the background's, and whether that is drawn (OPAQUE 2) or not (TRANSPARENT 1).
Public Sub DcTextLook(ByVal Dc As LongPtr, ByRef Color As Long, ByRef BkColor As Long, ByRef BkMode As Long)
    Dim d As GdiDc
    Set d = DcAt(Dc)
    If d Is Nothing Then Exit Sub
    Color = d.Fore: BkColor = d.Back: BkMode = d.Mode
End Sub

' A picture with a byte for each pixel (0 nothing, 255 all) in the text color; X, Y: its corner in the program's coordinates.
Public Sub GdiGlyph(ByVal Dc As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Bits As LongPtr, ByVal Stride As LongLong, ByVal Wide As Long, _
    ByVal High As Long)
    Dim d As GdiDc
    Set d = DcAt(Dc)
    If Not d Is Nothing Then d.Glyph X, Y, Bits, Stride, Wide, High
End Sub

Public Sub GdiFill(ByVal Dc As LongPtr, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    Dim d As GdiDc
    Set d = DcAt(Dc)
    If Not d Is Nothing Then d.FillColor X1, Y1, X2, Y2, Color
End Sub
