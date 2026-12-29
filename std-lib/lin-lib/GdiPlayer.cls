VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiPlayer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Plays a metafile on a device context, record by record. Old metafiles (WMF) use the mapping of the context, enhanced ones (EMF) have one of their own.
' What only printers, palettes and OpenGL use is passed over, and so are the drawings of EMF+ (such files have ordinary records too).
Option Explicit

Private Type PlayState            ' what the metafile's SaveDC keeps beside the context's own
    Align As Long                 ' SetTextAlign
    Font As LongLong              ' the LOGFONT, 0 for a stock font
    W11 As Double                 ' EMF: the world transform
    W12 As Double
    W21 As Double
    W22 As Double
    WX As Double
    WY As Double
    MapMode As Long               ' and the mapping to the pixels of the device it was made for
    WinX As Long
    WinY As Long
    WinW As Double
    WinH As Double
    ViewX As Long
    ViewY As Long
    ViewW As Double
    ViewH As Double
End Type

Private mDc As LongLong
Private mD As GdiDc
Private mNow As PlayState
Private mSaved() As PlayState
Private mDeep As Long
Private mThing() As LongLong      ' the table of handles
Private mFont() As LongLong       ' or where the LOGFONT is
Private mTaken() As Boolean
Private mCount As Long
Private mRecord As LongLong       ' where the record of now is
Private mWide As Boolean          ' texts and LOGFONTs are of 2 bytes a character (EMF)
Private mBase(0 To 3) As Double   ' EMF: from those pixels to the context's: scale and offset, across and down
Private mDevice(0 To 3) As Long   ' EMF: that device in pixels and millimeters
Private mClip As GdiRegion        ' EMF: what the context was clipped to
Private mClock As Boolean         ' arcs go with the clock

Private Sub Class_Terminate()
    Dim i As Long
    For i = 0 To mCount - 1
        If mThing(i) <> 0 Then DropHandle mThing(i)
    Next
End Sub

' ---------------------------------------------------------------- the table of handles

Private Sub Room(ByVal N As Long)
    If N <= mCount Then Exit Sub
    ReDim Preserve mThing(0 To N - 1), mFont(0 To N - 1), mTaken(0 To N - 1)
    mCount = N
End Sub

' Place -1: the first free one.
Private Sub Keep(ByVal Place As Long, ByVal Thing As LongLong, Optional ByVal Font As LongLong)
    If Place > 65535 Then
        DropHandle Thing
        Exit Sub
    End If
    If Place < 0 Then
        For Place = 0 To mCount - 1
            If Not mTaken(Place) Then Exit For
        Next
    End If
    If Place >= mCount Then Room Place + 16
    If mThing(Place) <> 0 Then DropHandle mThing(Place)
    mThing(Place) = Thing: mFont(Place) = Font: mTaken(Place) = True
End Sub

Private Sub Drop(ByVal Place As Long)
    If Place < 0 Or Place >= mCount Then Exit Sub
    If mThing(Place) <> 0 Then DropHandle mThing(Place)
    mThing(Place) = 0: mTaken(Place) = False
End Sub

Private Sub Choose1(ByVal Place As Long)
    If Place < -1 Then                                     ' (the highest bit: a stock object)
        Place = Place And &HFF
        If Place >= 10 And Place <= 17 Then mNow.Font = 0
        Gdi.SelectObject mDc, Gdi.GetStockObject(Place)
    ElseIf Place >= 0 And Place < mCount Then
        If mFont(Place) <> 0 And mThing(Place) = 0 Then mNow.Font = mFont(Place) Else Gdi.SelectObject mDc, mThing(Place)
    End If
End Sub

Private Sub SaveIt()
    If mDeep = 0 Then ReDim mSaved(0 To 7) Else If mDeep > UBound(mSaved) Then ReDim Preserve mSaved(0 To mDeep * 2)
    mSaved(mDeep) = mNow
    mDeep = mDeep + 1
    mD.Save
End Sub

Private Sub RestoreIt(ByVal N As Long)
    If N < 0 Then N = mDeep + N + 1
    If N < 1 Or N > mDeep Then Exit Sub
    mD.Restore N - mDeep - 1
    mDeep = N - 1
    mNow = mSaved(mDeep)
End Sub

' ---------------------------------------------------------------- pictures in records

' The picture of a BITMAPINFO at Info with pixels at Bits (0: right behind it), selected in a new context. 0: none. Ends: where the record ends.
Private Function PictureDc(ByVal Info As LongLong, ByVal Bits As LongLong, ByVal Ends As LongLong, ByVal Fore As Long, ByVal Back As Long, _
    Optional ByVal Rows As Long) As LongLong
    Dim b As LongLong, dc As LongLong
    b = MakePicture(Info, Bits, Ends, Rows)
    If b = 0 Then Exit Function
    dc = Gdi.CreateCompatibleDC(0)
    Gdi.SelectObject dc, b
    DropHandle b
    Gdi.SetTextColor dc, Fore
    Gdi.SetBkColor dc, Back
    PictureDc = dc
End Function

' Rows: how many there are, when it is not the height that BITMAPINFO has.
Private Function MakePicture(ByVal Info As LongLong, ByVal Bits As LongLong, ByVal Ends As LongLong, Optional ByVal Rows As Long) As LongLong
    Dim h(0 To 265) As Long, p As LongLong, n As Long, depth As Long, i As Long, size As LongLong
    If Info < mRecord Or Info + 16 > Ends Then Exit Function
    If MemLong(Info) = 12 Then                             ' BITMAPCOREHEADER: sizes of 2 bytes, colors of 3
        depth = MemInteger(Info + 10)
        h(0) = 40: h(1) = MemInteger(Info + 4) And 65535: h(2) = MemInteger(Info + 6) And 65535: h(3) = MemLong(Info + 8)
        If depth <= 8 Then n = ShiftLeft(1, depth)
        For i = 0 To n - 1: h(10 + i) = MemLong(Info + 12 + i * 3^) And &HFFFFFF: Next
        n = 12 + n * 3
    Else
        If MemLong(Info) < 40 Or Info + 40 > Ends Then Exit Function
        depth = MemInteger(Info + 14): n = MemLong(Info + 32)
        If depth <= 8 Then
            If n <= 0 Or n > ShiftLeft(1, depth) Then n = ShiftLeft(1, depth)
        ElseIf MemLong(Info + 16) = 3 And MemLong(Info) = 40 Then
            n = 3
        End If
        If n < 0 Or n > 256 Then Exit Function
        If Info + MemLong(Info) + n * 4^ > Ends Then Exit Function
        MemCopy VarPtr(h(0)), Info, 40
        MemCopy VarPtr(h(10)), Info + IIf(depth > 8, 40, MemLong(Info)), n * 4^
        h(0) = 40
        n = MemLong(Info) + n * 4
    End If
    If Rows > 0 Then h(2) = Rows
    If Bits = 0 Then Bits = Info + n
    size = ((h(1) * CLngLng(depth) + 31) \ 32) * 4 * Abs(h(2))
    If size <= 0 Or Bits < Info Or Bits + size > Ends Then Exit Function
    MakePicture = Gdi.CreateDIBSection(0, VarPtr(h(0)), 0, VarPtr(p), 0, 0)
    If MakePicture <> 0 Then MemCopy p, Bits, size
End Function

' A bitmap of a WMF from before there were DIBs: width, height, bytes of a row, planes and bits after 2 bytes.
Private Function OldPictureDc(ByVal P As LongLong, ByVal Ends As LongLong) As LongLong
    Dim b As LongLong
    If P + 10 > Ends Then Exit Function
    If P + 10 + CLngLng(MemInteger(P + 6)) * MemInteger(P + 4) > Ends Then Exit Function
    b = Gdi.CreateBitmap(MemInteger(P + 2), MemInteger(P + 4), MemByte(P + 8), MemByte(P + 9), P + 10)
    If b = 0 Then Exit Function
    OldPictureDc = Gdi.CreateCompatibleDC(0)
    Gdi.SelectObject OldPictureDc, b
    DropHandle b
End Function

' Src: a context with the picture, that is deleted then. Low: Y counts from the lowest row.
Private Sub Copy(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Src As LongLong, ByVal SX As Long, ByVal SY As Long, _
    ByVal SW As Long,     ByVal SH As Long, ByVal Rop As Long, ByVal Low As Boolean)
    Dim s As GdiDc
    If Src = 0 Then
        If Not mD.UsesSource(Rop \ 65536 And 255) Then Gdi.BitBlt mDc, X, Y, W, H, 0, 0, 0, Rop
        Exit Sub
    End If
    Set s = ThingAt(Src)
    If Low Then SY = s.Map.High - SY - SH
    mD.ToBox X, Y, W, H
    If W <> 0 And H <> 0 Then mD.Blit X, Y, W, H, s, SX, SY, SW, SH, Rop \ 65536 And 255, Low
    DropHandle Src
End Sub

' ---------------------------------------------------------------- texts

Private Function Extent(ByVal Steps As LongLong, ByVal N As Long, ByVal Size As Long) As Long
    Dim i As Long
    For i = 0 To N - 1
        If Size = 2 Then Extent = Extent + MemInteger(Steps + i * 2^) Else Extent = Extent + MemLong(Steps + i * 4^)
    Next
End Function

' The font of now, in pixels.
Private Function MakeFont(ByVal ScaleW As Double, ByVal ScaleH As Double) As LongLong
    Dim f As LongLong, face As String, i As Long, c As Long, v(0 To 4) As Long
    f = mNow.Font
    If f = 0 Then Exit Function
    For i = 0 To 4
        If mWide Then v(i) = MemLong(f + i * 4^) Else v(i) = MemInteger(f + i * 2^)
    Next
    f = f + IIf(mWide, 20, 10)
    For i = 0 To 31
        If mWide Then c = MemInteger(f + 8 + i * 2^) Else c = MemByte(f + 8 + i)
        If c = 0 Then Exit For
        face = face & IIf(mWide, ChrW$(c), Chr$(c And 255))
    Next
    MakeFont = Win32.CreateFontW(CLng(v(0) * ScaleH), CLng(v(1) * ScaleW), v(2), v(3), v(4), MemByte(f), MemByte(f + 1), MemByte(f + 2), MemByte(f + 3), _
        MemByte(f + 4), MemByte(f + 5), MemByte(f + 6), MemByte(f + 7), StrPtr(face))
End Function

' Text at X, Y as SetTextAlign says. Box: 4 Longs, with ETO_OPAQUE (2) filled and with ETO_CLIPPED (4) all that is seen. Steps: the width of each character
' (StepSize bytes a number), 0 for those of the font.
Private Sub Say(ByVal Text As String, ByVal X As Long, ByVal Y As Long, ByVal Options As Long, ByVal Box As LongLong, ByVal Steps As LongLong, _
    ByVal StepSize As Long)
    Dim w As Double, h As Double, f As LongLong, n As Long, size(0 To 1) As Long, tm(0 To 19) As Long, px As Double, py As Double, i As Long
    Dim cx As Long, cy As Long, wide As Double
    n = Len(Text)
    If (mNow.Align And 1) <> 0 Then mD.Position cx, cy, 0, 0: X = cx: Y = cy
    If Box <> 0 And (Options And 2) <> 0 Then mD.FillColor MemLong(Box), MemLong(Box + 4), MemLong(Box + 8), MemLong(Box + 12), mD.Back
    If n = 0 Then Exit Sub
    mD.Scales w, h
    f = MakeFont(w, h)
    mD.Save
    If Box <> 0 And (Options And 4) <> 0 Then mD.ClipBox MemLong(Box), MemLong(Box + 4), MemLong(Box + 8), MemLong(Box + 12), 1
    px = mD.ToX(X): py = mD.ToY(Y)
    mD.Plainly
    If f <> 0 Then Gdi.SelectObject mDc, f
    Win32.GetTextExtentPoint32W mDc, StrPtr(Text), n, VarPtr(size(0))
    Win32.GetTextMetricsW mDc, VarPtr(tm(0))
    wide = size(0)
    If Steps <> 0 Then wide = Extent(Steps, n, StepSize) * w
    Select Case mNow.Align And 6
    Case 2: px = px - wide
    Case 6: px = px - wide / 2
    End Select
    Select Case mNow.Align And 24
    Case 8: py = py - tm(0)                                ' TA_BOTTOM
    Case 24: py = py - tm(1)                               ' TA_BASELINE
    End Select
    If Steps = 0 Then
        Win32.TextOutW mDc, CLng(px), CLng(py), StrPtr(Text), n
    Else
        For i = 0 To n - 1
            Win32.TextOutW mDc, CLng(px + Extent(Steps, i, StepSize) * w), CLng(py), StrPtr(Text) + i * 2^, 1
        Next
    End If
    mD.Restore -1
    If f <> 0 Then Win32.DeleteObject f
    If (mNow.Align And 1) <> 0 And w > 0 Then cx = cx + wide / w: mD.MoveTo cx, cy
End Sub

Private Function TextAt(ByVal P As LongLong, ByVal N As Long, ByVal Wide As Boolean) As String
    Dim i As Long
    TextAt = Space$(N)
    For i = 0 To N - 1
        If Wide Then MemInteger(StrPtr(TextAt) + i * 2^) = MemInteger(P + i * 2^) Else Mid$(TextAt, i + 1, 1) = Chr$(MemByte(P + i))
    Next
End Function

' ---------------------------------------------------------------- old metafiles

Private Function W(ByVal R As LongLong, ByVal I As Long) As Long
    W = MemInteger(R + 6 + I * 2^)
End Function

Friend Sub PlayOld(ByVal Dc As LongLong, ByVal D As GdiDc, ByVal M As GdiMeta)
    Dim r As LongLong, ends As LongLong, n As LongLong, pen As LongLong, brush As LongLong
    mDc = Dc: Set mD = D
    Room 16
    pen = Gdi.SelectObject(Dc, Gdi.GetStockObject(7)): Gdi.SelectObject Dc, pen          ' (what is selected before and after)
    brush = Gdi.SelectObject(Dc, Gdi.GetStockObject(0)): Gdi.SelectObject Dc, brush
    ends = M.At + M.Size
    r = M.At + MemInteger(M.At + 2) * 2
    On Error Resume Next                                   ' (a record with impossible numbers is passed over)
    Do While r + 6 <= ends
        n = MemLong(r) * 2^
        If n < 6 Or r + n > ends Or MemInteger(r + 4) = 0 Then Exit Do
        ' (what a record needs may be missing in a broken file: only whole ones are played)
        If n >= 6 + OldNeeds(MemInteger(r + 4)) Then mRecord = r: OldRecord r, r + n
        r = r + n
    Loop
    If mDeep > 0 Then RestoreIt 1
    mD.PathStop
    Gdi.SelectObject Dc, pen
    Gdi.SelectObject Dc, brush
End Sub

' How many bytes a record has at least: twice the high byte of its number says how many parameters there are.
Private Function OldNeeds(ByVal Code As Integer) As Long
    OldNeeds = ((Code And &HFF00&) \ 256) * 2
End Function

Private Sub OldRecord(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim a As Long, b As Long, n As Long, src As LongLong, p As LongLong
    Select Case MemInteger(R + 4) And 65535
    Case &H102: Gdi.SetBkMode mDc, W(R, 0)
    Case &H103: Gdi.SetMapMode mDc, W(R, 0)
    Case &H104: Gdi.SetROP2 mDc, W(R, 0)
    Case &H106: Gdi.SetPolyFillMode mDc, W(R, 0)
    Case &H107: Gdi.SetStretchBltMode mDc, W(R, 0)
    Case &H12E: mNow.Align = W(R, 0)
    Case &H201: Gdi.SetBkColor mDc, MemLong(R + 6)
    Case &H209: Gdi.SetTextColor mDc, MemLong(R + 6)
    Case &H20B: Gdi.SetWindowOrgEx mDc, W(R, 1), W(R, 0), 0
    Case &H20C: Gdi.SetWindowExtEx mDc, W(R, 1), W(R, 0), 0
    Case &H20D: Gdi.SetViewportOrgEx mDc, W(R, 1), W(R, 0), 0
    Case &H20E: Gdi.SetViewportExtEx mDc, W(R, 1), W(R, 0), 0
    Case &H20F: mD.WindowOrigin a, b: Gdi.SetWindowOrgEx mDc, a + W(R, 1), b + W(R, 0), 0
    Case &H211: mD.ViewOrigin a, b: Gdi.SetViewportOrgEx mDc, a + W(R, 1), b + W(R, 0), 0
    Case &H410
        mD.WindowSize a, b
        If W(R, 0) <> 0 And W(R, 2) <> 0 Then Gdi.SetWindowExtEx mDc, a * CLngLng(W(R, 3)) \ W(R, 2), b * CLngLng(W(R, 1)) \ W(R, 0), 0
    Case &H412
        mD.ViewSize a, b
        If W(R, 0) <> 0 And W(R, 2) <> 0 Then Gdi.SetViewportExtEx mDc, a * CLngLng(W(R, 3)) \ W(R, 2), b * CLngLng(W(R, 1)) \ W(R, 0), 0
    Case &H213: Gdi.LineTo mDc, W(R, 1), W(R, 0)
    Case &H214: Gdi.MoveToEx mDc, W(R, 1), W(R, 0), 0
    Case &H415: Gdi.ExcludeClipRect mDc, W(R, 3), W(R, 2), W(R, 1), W(R, 0)
    Case &H416: Gdi.IntersectClipRect mDc, W(R, 3), W(R, 2), W(R, 1), W(R, 0)
    Case &H418: Gdi.Ellipse mDc, W(R, 3), W(R, 2), W(R, 1), W(R, 0)
    Case &H41B: Gdi.Rectangle mDc, W(R, 3), W(R, 2), W(R, 1), W(R, 0)
    Case &H61C: Gdi.RoundRect mDc, W(R, 5), W(R, 4), W(R, 3), W(R, 2), W(R, 1), W(R, 0)
    Case &H817: mD.Arc W(R, 7), W(R, 6), W(R, 5), W(R, 4), W(R, 3), W(R, 2), W(R, 1), W(R, 0), 0
    Case &H81A: mD.Arc W(R, 7), W(R, 6), W(R, 5), W(R, 4), W(R, 3), W(R, 2), W(R, 1), W(R, 0), 1
    Case &H830: mD.Arc W(R, 7), W(R, 6), W(R, 5), W(R, 4), W(R, 3), W(R, 2), W(R, 1), W(R, 0), 2
    Case &H41F: Gdi.SetPixel mDc, W(R, 3), W(R, 2), MemLong(R + 6)
    Case &H324, &H325
        n = W(R, 0)
        If n > 0 And R + 8 + n * 4^ <= Ends Then mD.Figures R + 8, VarPtr(n), 1, MemInteger(R + 4) = &H324, True
    Case &H538: OldPolygons R, Ends
    Case &H1E: SaveIt
    Case &H127: RestoreIt W(R, 0)
    Case &H12C: If W(R, 0) = 0 Then Gdi.SelectClipRgn mDc, 0 Else Choose1 W(R, 0)
    Case &H12D: Choose1 W(R, 0)
    Case &H1F0: Drop W(R, 0)
    Case &H2FA: Keep -1, Gdi.CreatePen(W(R, 0) And 15, Abs(W(R, 1)), MemLong(R + 12))
    Case &H2FB: Keep -1, 0, R + 6
    Case &H2FC: Keep -1, NewBrush(W(R, 0), MemLong(R + 8), W(R, 3))
    Case &H142: Keep -1, DibBrush(R + 10, 0, Ends)
    Case &H1F9, &HF7: Keep -1, 0                              ' (CreatePatternBrush, CreatePalette: they take a place)
    Case &H6FF: Keep -1, OldRegion(R, Ends)
    Case &H61D: Copy W(R, 5), W(R, 4), W(R, 3), W(R, 2), 0, 0, 0, 0, 0, MemLong(R + 6), False
    Case &H922, &H940
        If (Ends - R) \ 2 = (MemInteger(R + 4) And &HFF00&) \ 256 + 3 Then
            Copy W(R, 8), W(R, 7), W(R, 6), W(R, 5), 0, 0, 0, 0, 0, MemLong(R + 6), False
        Else
            If MemInteger(R + 4) = &H922 Then src = OldPictureDc(R + 22, Ends) Else src = PictureDc(R + 22, 0, Ends, mD.Fore, mD.Back)
            If src <> 0 Then Copy W(R, 7), W(R, 6), W(R, 5), W(R, 4), src, W(R, 3), W(R, 2), W(R, 5), W(R, 4), MemLong(R + 6), False
        End If
    Case &HB23, &HB41
        If (Ends - R) \ 2 = (MemInteger(R + 4) And &HFF00&) \ 256 + 3 Then
            Copy W(R, 10), W(R, 9), W(R, 8), W(R, 7), 0, 0, 0, 0, 0, MemLong(R + 6), False
        Else
            If MemInteger(R + 4) = &HB23 Then src = OldPictureDc(R + 26, Ends) Else src = PictureDc(R + 26, 0, Ends, mD.Fore, mD.Back)
            If src <> 0 Then Copy W(R, 9), W(R, 8), W(R, 7), W(R, 6), src, W(R, 5), W(R, 4), W(R, 3), W(R, 2), MemLong(R + 6), False
        End If
    Case &HF43
        src = PictureDc(R + 28, 0, Ends, mD.Fore, mD.Back)
        If src <> 0 Then Copy W(R, 10), W(R, 9), W(R, 8), W(R, 7), src, W(R, 6), W(R, 5), W(R, 4), W(R, 3), MemLong(R + 6), True
    Case &HD33
        src = PictureDc(R + 24, 0, Ends, mD.Fore, mD.Back)
        If src <> 0 Then ToDevice W(R, 8), W(R, 7), W(R, 6), W(R, 5), src, W(R, 4), W(R, 3) - W(R, 2)
    Case &H521
        n = W(R, 0): p = R + 8 + ((n + 1) And -2)
        If n > 0 And p + 4 <= Ends Then Say TextAt(R + 8, n, False), MemInteger(p + 2), MemInteger(p), 0, 0, 0, 0
    Case &HA32: OldText R, Ends
    End Select
End Sub

' SetDIBitsToDevice: pixel for pixel, whatever the mapping is.
Private Sub ToDevice(ByVal X As Long, ByVal Y As Long, ByVal PixW As Long, ByVal PixH As Long, ByVal Src As LongLong, ByVal SX As Long, ByVal SY As Long)
    Dim s As GdiDc
    Set s = ThingAt(Src)
    mD.Blit mD.ToX(X), mD.ToY(Y), PixW, PixH, s, SX, s.Map.High - SY - PixH, PixW, PixH, 204, True
    DropHandle Src
End Sub

Private Function NewBrush(ByVal Style As Long, ByVal Color As Long, ByVal Hatch As Long) As LongLong
    Select Case Style
    Case 1: NewBrush = Gdi.GetStockObject(5)
    Case 2: NewBrush = Gdi.CreateHatchBrush(Hatch, Color)
    Case Else: NewBrush = Gdi.CreateSolidBrush(Color)
    End Select
End Function

Private Function DibBrush(ByVal Info As LongLong, ByVal Bits As LongLong, ByVal Ends As LongLong) As LongLong
    Dim b As LongLong
    b = MakePicture(Info, Bits, Ends)
    If b = 0 Then Exit Function
    DibBrush = Gdi.CreatePatternBrush(b)
    DropHandle b
End Function

Private Sub OldPolygons(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim n As Long, c() As Long, i As Long, sum As Long, p As LongLong
    n = W(R, 0): p = R + 8 + n * 2^
    If n < 1 Or p > Ends Then Exit Sub
    ReDim c(0 To n - 1)
    For i = 0 To n - 1: c(i) = W(R, i + 1): sum = sum + c(i): Next
    If p + sum * 4^ <= Ends Then mD.Figures p, VarPtr(c(0)), n, True, True
End Sub

' Lines of pixels: how many numbers, the first and the last line, and from where to where.
Private Function OldRegion(ByVal R As LongLong, ByVal Ends As LongLong) As LongLong
    Dim p As LongLong, i As Long, k As Long, n As Long, one As LongLong
    OldRegion = Gdi.CreateRectRgn(0, 0, 0, 0)
    p = R + 28
    For i = 1 To W(R, 5)
        If p + 6 > Ends Then Exit For
        n = MemInteger(p)
        If n < 0 Or p + 8 + n * 2^ > Ends Then Exit For
        For k = 0 To n - 2 Step 2
            one = Gdi.CreateRectRgn(MemInteger(p + 6 + k * 2^), MemInteger(p + 2), MemInteger(p + 8 + k * 2^), MemInteger(p + 4) + 1)
            Gdi.CombineRgn OldRegion, OldRegion, one, 2
            DropHandle one
        Next
        p = p + 8 + n * 2^
    Next
End Function

Private Sub OldText(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim n As Long, opts As Long, box(0 To 3) As Long, i As Long, p As LongLong, steps As LongLong
    n = W(R, 2): opts = W(R, 3): p = R + 14
    If n < 0 Then Exit Sub
    If (opts And 6) <> 0 Then
        If p + 8 > Ends Then Exit Sub
        For i = 0 To 3: box(i) = MemInteger(p + i * 2^): Next
        p = p + 8
    End If
    steps = p + ((n + 1) And -2)
    If steps > Ends Then Exit Sub
    If steps + n * 2^ > Ends Then steps = 0
    Say TextAt(p, n, False), W(R, 1), W(R, 0), opts, IIf((opts And 6) <> 0, VarPtr(box(0)), 0^), steps, 2
End Sub

' ---------------------------------------------------------------- enhanced metafiles

' Box: the rectangle of the picture, in the context's units (its lines through the last pixels too).
Friend Sub PlayNew(ByVal Dc As LongLong, ByVal D As GdiDc, ByVal M As GdiMeta, ByVal Box As LongLong)
    Dim r As LongLong, ends As LongLong, n As Long, i As Long, f(0 To 3) As Double, b(0 To 3) As Double, flat As Boolean
    mDc = Dc: Set mD = D: mWide = True
    For i = 0 To 3: mDevice(i) = MemLong(M.At + 72 + i * 4): Next
    For i = 0 To 3
        If mDevice(i) <= 0 Then Exit Sub
        f(i) = MemLong(M.At + 24 + i * 4) / 100# * mDevice(i And 1) / mDevice(2 + (i And 1))            ' the frame, in pixels of that device
        If (i And 1) = 0 Then b(i) = D.ToX(MemLong(Box + i * 4)) Else b(i) = D.ToY(MemLong(Box + i * 4))
    Next
    flat = f(2) = f(0) Or f(3) = f(1)                     ' (a frame without a size: as large as it was made)
    For i = 0 To 1
        mBase(i * 2) = 1
        If Not flat Then mBase(i * 2) = (b(i + 2) - b(i)) / (f(i + 2) - f(i))
        mBase(i * 2 + 1) = b(i) - f(i) * mBase(i * 2)
    Next
    If Abs(mBase(0) - 1) < 0.001 And Abs(mBase(2) - 1) < 0.001 Then mBase(0) = 1: mBase(2) = 1    ' (as good as the same size)
    D.Save
    Set mClip = D.Clip
    mNow.W11 = 1: mNow.W22 = 1: mNow.MapMode = 1: mNow.WinW = 1: mNow.WinH = 1: mNow.ViewW = 1: mNow.ViewH = 1
    Room (MemInteger(M.At + 56) And 65535) + 1
    Gdi.SelectObject Dc, Gdi.GetStockObject(7): Gdi.SelectObject Dc, Gdi.GetStockObject(0)
    D.Fore = 0: D.Back = &HFFFFFF: D.Mode = 2: D.Rop = 13: D.FillMode = 1: D.Stretch = 1
    Remap
    ends = M.At + M.Size
    r = M.At + MemLong(M.At + 4)
    On Error Resume Next                                   ' (a record with impossible numbers is passed over)
    Do While r + 8 <= ends
        n = MemLong(r + 4)
        If n < 8 Or (n And 3) <> 0 Or r + n > ends Or MemLong(r) = 14 Then Exit Do
        If n >= NewNeeds(MemLong(r)) Then mRecord = r: NewRecord r, r + n
        r = r + n
    Loop
    D.PathStop
    D.Restore -1 - mDeep
End Sub

' The world, then the page, then the picture's place.
Private Sub Remap()
    Dim t(0 To 5) As Double, sx As Double, sy As Double, ox As Double, oy As Double
    With mNow
        sx = .ViewW / .WinW * mBase(0): ox = (.ViewX - .WinX * .ViewW / .WinW) * mBase(0) + mBase(1)
        sy = .ViewH / .WinH * mBase(2): oy = (.ViewY - .WinY * .ViewH / .WinH) * mBase(2) + mBase(3)
        t(0) = .W11 * sx: t(1) = .W12 * sy: t(2) = .W21 * sx: t(3) = .W22 * sy
        t(4) = .WX * sx + ox: t(5) = .WY * sy + oy
    End With
    mD.SetWorld t
End Sub

Private Sub PageMode(ByVal Mode As Long)
    Dim unit As Double
    With mNow
        .MapMode = Mode
        If Mode = 1 Then .WinW = 1: .WinH = 1: .ViewW = 1: .ViewH = 1
        If Mode >= 2 And Mode <= 7 Then
            unit = Choose(Mode - 1, 10#, 100#, 100 / 25.4, 1000 / 25.4, 1440 / 25.4, 10#)               ' units in a millimeter
            .WinW = mDevice(2) * unit: .WinH = mDevice(3) * unit
            .ViewW = mDevice(0): .ViewH = -mDevice(1)
        End If
    End With
    Remap
End Sub

' MM_ISOTROPIC: a unit is as long across as down.
Private Sub KeepShape()
    Dim a As Double, b As Double
    With mNow
        If .MapMode = 7 Then
            a = Abs(.ViewW / .WinW): b = Abs(.ViewH / .WinH)
            If a > b Then .ViewW = .ViewW * b / a Else If a > 0 Then .ViewH = .ViewH * a / b
        End If
    End With
    Remap
End Sub

' How many bytes the records that are played have at least.
Private Function NewNeeds(ByVal Code As Long) As Long
    Select Case Code
    Case 2 To 6, 85 To 89: NewNeeds = 28
    Case 7, 8, 90, 91: NewNeeds = 32
    Case 9 To 12, 15, 27, 54, 34, 36, 40, 37, 17 To 25, 57, 67, 13: NewNeeds = 12
    Case 26, 29, 30, 42, 43, 31, 32, 39, 75: NewNeeds = 24
    Case 35: NewNeeds = 32
    Case 38: NewNeeds = 28
    Case 44: NewNeeds = 32
    Case 45 To 47, 55: NewNeeds = 40
    Case 76, 77, 78, 114: NewNeeds = 100
    Case 80, 84, 83: NewNeeds = 76
    Case 81: NewNeeds = 80
    Case 82: NewNeeds = 104
    Case 93, 94: NewNeeds = 32
    Case 95: NewNeeds = 52
    End Select
End Function

Private Sub NewRecord(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim a As Long, b As Long, src As LongLong, m(0 To 5) As Double, i As Long
    a = MemLong(R + 8)
    If Ends - R >= 16 Then b = MemLong(R + 12)
    Select Case MemLong(R)
    Case 2, 5, 85, 88: Points R, Ends, True
    Case 3, 4, 6, 86, 87, 89: Points R, Ends, False
    Case 7, 8, 90, 91: ManyPoints R, Ends
    Case 9: If mNow.MapMode >= 7 And a <> 0 And b <> 0 Then mNow.WinW = a: mNow.WinH = b: KeepShape
    Case 10: mNow.WinX = a: mNow.WinY = b: Remap
    Case 11: If mNow.MapMode >= 7 And a <> 0 And b <> 0 Then mNow.ViewW = a: mNow.ViewH = b: KeepShape
    Case 12: mNow.ViewX = a: mNow.ViewY = b: Remap
    Case 15: mD.SetPixel a, b, MemLong(R + 16)
    Case 17: PageMode a
    Case 18: Gdi.SetBkMode mDc, a
    Case 19: Gdi.SetPolyFillMode mDc, a
    Case 20: Gdi.SetROP2 mDc, a
    Case 21: Gdi.SetStretchBltMode mDc, a
    Case 22: mNow.Align = a
    Case 24: Gdi.SetTextColor mDc, a
    Case 25: Gdi.SetBkColor mDc, a
    Case 27: Gdi.MoveToEx mDc, a, b, 0
    Case 29: Gdi.ExcludeClipRect mDc, a, b, MemLong(R + 16), MemLong(R + 20)
    Case 30: Gdi.IntersectClipRect mDc, a, b, MemLong(R + 16), MemLong(R + 20)
    Case 31, 32
        If b = 0 Or MemLong(R + 20) = 0 Or a = 0 Or MemLong(R + 16) = 0 Or mNow.MapMode < 7 Then Exit Sub
        If MemLong(R) = 31 Then
            mNow.ViewW = mNow.ViewW * a / b: mNow.ViewH = mNow.ViewH * MemLong(R + 16) / MemLong(R + 20)
        Else
            mNow.WinW = mNow.WinW * a / b: mNow.WinH = mNow.WinH * MemLong(R + 16) / MemLong(R + 20)
        End If
        KeepShape
    Case 33: SaveIt
    Case 34: RestoreIt a
    Case 35: ReadMatrix R + 8, m: World m, 4
    Case 36
        If a >= 2 And Ends - R < 36 Then Exit Sub
        ' (behind the matrix is how: 1 none, 2 before the one of now, 3 after it, 4 in its place)
        ReadMatrix R + 8, m
        World m, MemLong(R + 32)
    Case 37: Choose1 a
    Case 38: Keep a, Gdi.CreatePen(b And 15, Abs(MemLong(R + 16)), MemLong(R + 24))
    Case 39: Keep a, NewBrush(b, MemLong(R + 16), MemLong(R + 20))
    Case 40: Drop a
    Case 42: mD.Shape 3, a, b, MemLong(R + 16), MemLong(R + 20), 0, 0, 0, 0
    Case 43
        If mD.Straight Then
            mD.Rectangle a, b, MemLong(R + 16), MemLong(R + 20)
        Else
            mD.Shape 5, a, b, MemLong(R + 16), MemLong(R + 20), 0, 0, 0, 0
        End If
    Case 44: mD.Shape 4, a, b, MemLong(R + 16), MemLong(R + 20), MemLong(R + 24), MemLong(R + 28), 0, 0
    Case 45, 55: NewArc R, 0
    Case 46: NewArc R, 2
    Case 47: NewArc R, 1
    Case 54: If mD.Straight Then mD.LineTo a, b Else mD.PathTo a, b
    Case 57: mClock = a = 2
    Case 59: mD.PathBegin
    Case 60, 68: mD.PathStop: If MemLong(R) = 68 Then mD.PathBegin: mD.PathStop
    Case 61: mD.PathClose
    Case 62: mD.PathUse 1, 0
    Case 63: mD.PathUse 3, 0
    Case 64: mD.PathUse 2, 0
    Case 67: mD.PathUse 4, a: ClipAgain a
    Case 75: NewRegion R, Ends
    Case 76, 77, 78, 114: NewBlit R, Ends
    Case 80
        src = PictureDc(R + MemLong(R + 48), R + MemLong(R + 56), Ends, 0, &HFFFFFF, MemLong(R + 72))
        If src <> 0 Then Copy MemLong(R + 24), MemLong(R + 28), MemLong(R + 40), MemLong(R + 44), src, MemLong(R + 32), MemLong(R + 36) - MemLong(R + 68), _
            MemLong(R + 40), MemLong(R + 44), &HCC0020, True
    Case 81
        If MemLong(R + 52) > 0 Then src = PictureDc(R + MemLong(R + 48), R + MemLong(R + 56), Ends, 0, &HFFFFFF)
        Copy MemLong(R + 24), MemLong(R + 28), MemLong(R + 72), MemLong(R + 76), src, MemLong(R + 32), MemLong(R + 36), MemLong(R + 40), MemLong(R + 44), _
            MemLong(R + 68), True
    Case 82: Keep a, 0, R + 12
    Case 83, 84: NewText R, Ends
    Case 93, 94: Keep a, DibBrush(R + MemLong(R + 16), R + MemLong(R + 24), Ends)
    Case 95: NewPen a, MemLong(R + 28), MemLong(R + 32), MemLong(R + 36), MemLong(R + 40)
    End Select
End Sub

' Style: the kind of line in the low 4 bits, PS_GEOMETRIC &H10000. Others are of one pixel in every scale.
Private Sub NewPen(ByVal Place As Long, ByVal Style As Long, ByVal Wide As Long, ByVal Brush As Long, ByVal Color As Long)
    Dim s As Long, p As GdiPen
    s = Style And 15
    If s > 6 Then s = 0
    If Brush = 1 Then s = 5
    Set p = New GdiPen
    p.Take s, IIf((Style And &H10000) <> 0, Wide, 0), Color
    p.Shape Style \ 256, Style \ 4096
    Keep Place, GdiHandle(p)
End Sub

Private Sub ReadMatrix(ByVal At As LongLong, M() As Double)
    Dim s(0 To 5) As Single, i As Long
    MemCopy VarPtr(s(0)), At, 24
    For i = 0 To 5: M(i) = s(i): Next
End Sub

' The world transform becomes M (How 4), or M before (2) or after (3) what it was; 1: none.
Private Sub World(M() As Double, ByVal How As Long)
    Dim a(0 To 5) As Double, b(0 To 5) As Double, i As Long
    With mNow
        b(0) = .W11: b(1) = .W12: b(2) = .W21: b(3) = .W22: b(4) = .WX: b(5) = .WY
        For i = 0 To 5
            Select Case How
            Case 1: a(i) = IIf(i = 0 Or i = 3, 1, 0): b(i) = a(i)
            Case 2: a(i) = M(i)
            Case 3: a(i) = b(i): b(i) = M(i)
            Case Else: a(i) = M(i): b(i) = IIf(i = 0 Or i = 3, 1, 0)
            End Select
        Next
        .W11 = a(0) * b(0) + a(1) * b(2): .W12 = a(0) * b(1) + a(1) * b(3)
        .W21 = a(2) * b(0) + a(3) * b(2): .W22 = a(2) * b(1) + a(3) * b(3)
        .WX = a(4) * b(0) + a(5) * b(2) + b(4): .WY = a(4) * b(1) + a(5) * b(3) + b(5)
    End With
    Remap
End Sub

Private Sub Points(ByVal R As LongLong, ByVal Ends As LongLong, ByVal Bent As Boolean)
    Dim n As Long, code As Long, short As Boolean
    code = MemLong(R): n = MemLong(R + 24)
    If code > 84 Then short = True: code = code - 83
    If n < 1 Or R + 28 + n * IIf(short, 4^, 8^) > Ends Then Exit Sub
    If code = 3 Then
        mD.Figures R + 28, VarPtr(n), 1, True, short
    ElseIf code = 4 Then
        mD.Figures R + 28, VarPtr(n), 1, False, short
    Else
        mD.Curves R + 28, n, Bent, short, code >= 5
    End If
End Sub

Private Sub ManyPoints(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim n As Long, i As Long, sum As LongLong, p As LongLong, short As Boolean
    n = MemLong(R + 24): p = R + 32 + n * 4^: short = MemLong(R) > 84
    If n < 1 Or p > Ends Then Exit Sub
    For i = 0 To n - 1
        If MemLong(R + 32 + i * 4^) < 0 Then Exit Sub
        sum = sum + MemLong(R + 32 + i * 4^)
    Next
    If p + sum * IIf(short, 4^, 8^) <= Ends Then mD.Figures p, R + 32, n, MemLong(R) = 8 Or MemLong(R) = 91, short
End Sub

Private Sub NewArc(ByVal R As LongLong, ByVal How As Long)
    Dim i As Long, v(0 To 7) As Long
    For i = 0 To 7: v(i) = MemLong(R + 8 + i * 4): Next
    If mClock Then
        For i = 4 To 5: v(i) = MemLong(R + 16 + i * 4): v(i + 2) = MemLong(R + 8 + i * 4): Next
    End If
    mD.Shape How, v(0), v(1), v(2), v(3), v(4), v(5), v(6), v(7)
End Sub

' The clipping of the metafile stays inside the one the context had.
Private Sub ClipAgain(ByVal Mode As Long)
    If Mode = 5 And Not mClip Is Nothing Then mD.ClipTo mClip, 1
End Sub

Private Sub NewRegion(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim all As LongLong, one As LongLong, p As LongLong, i As Long, v(0 To 3) As Long, k As Long, mode As Long
    mode = MemLong(R + 12)
    If MemLong(R + 8) < 32 Then
        mD.ClipTo Nothing, 5
        ClipAgain 5
        Exit Sub
    End If
    p = R + 16
    If p + 32 > Ends Then Exit Sub
    If p + MemLong(p) + MemLong(p + 8) * 16^ > Ends Or MemLong(p) < 32 Then Exit Sub
    all = Gdi.CreateRectRgn(0, 0, 0, 0)
    For i = 0 To MemLong(p + 8) - 1
        For k = 0 To 3: v(k) = Int(MemLong(p + MemLong(p) + i * 16^ + k * 4) * mBase((k And 1) * 2) + mBase((k And 1) * 2 + 1) + 0.5): Next
        one = Gdi.CreateRectRgn(v(0), v(1), v(2), v(3))
        Gdi.CombineRgn all, all, one, 2
        DropHandle one
    Next
    mD.ClipTo ThingAt(all), mode
    DropHandle all
    ClipAgain mode
End Sub

Private Sub NewBlit(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim src As LongLong, sw As Long, sh As Long, x As Long, y As Long, w As Long, h As Long, s As GdiDc, sx As Long, sy As Long, t(0 To 5) As Double
    x = MemLong(R + 24): y = MemLong(R + 28): w = MemLong(R + 32): h = MemLong(R + 36)
    If MemLong(R + 88) > 0 Then src = PictureDc(R + MemLong(R + 84), R + MemLong(R + 92), Ends, 0, MemLong(R + 76))
    sx = MemLong(R + 44): sy = MemLong(R + 48): sw = w: sh = h
    If (MemLong(R) = 77 Or MemLong(R) = 114) And Ends - R >= 108 Then sw = MemLong(R + 100): sh = MemLong(R + 104)
    ' (the record has the context's coordinates of the source, and how they become those of its picture)
    ReadMatrix R + 52, t
    sx = Int(sx * t(0) + t(4) + 0.5): sy = Int(sy * t(3) + t(5) + 0.5): sw = Int(sw * t(0) + 0.5): sh = Int(sh * t(3) + 0.5)
    If MemLong(R) = 114 Then
        If src = 0 Then Exit Sub
        Set s = ThingAt(src)
        mD.ToBox x, y, w, h
        mD.Blend x, y, w, h, s, sx, sy, sw, sh, MemByte(R + 42), MemByte(R + 43) = 1
        DropHandle src
    Else
        Copy x, y, w, h, src, sx, sy, sw, sh, MemLong(R + 40) And &HFFFFFF, False
    End If
End Sub

Private Sub NewText(ByVal R As LongLong, ByVal Ends As LongLong)
    Dim n As Long, p As LongLong, steps As LongLong, opts As Long, wide As Boolean
    n = MemLong(R + 44): p = R + MemLong(R + 48): opts = MemLong(R + 52): wide = MemLong(R) = 84
    If n < 0 Or p < R Or p + n * IIf(wide, 2^, 1^) > Ends Then Exit Sub
    If MemLong(R + 72) > 0 Then steps = R + MemLong(R + 72)
    If steps + n * 4^ > Ends Then steps = 0
    Say TextAt(p, n, wide), MemLong(R + 36), MemLong(R + 40), opts, IIf((opts And 6) <> 0, R + 56, 0^), steps, 4
End Sub
