VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StdPicture"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Index", "450"
' A picture: a bitmap, an icon (or cursor) or a metafile (vb6-lang/24-app-and-globals.md "StdPicture"). Programs also call the class
' Picture, IPicture and IPictureDisp. Reading files is in Pictures.bas.
Option Explicit

Private mKind As Integer          ' Type: -1 for a new one, 0 none, 1 bitmap, 2 metafile, 3 icon, 4 enhanced metafile
Private mHandle As LongLong
Private mBits As LongLong         ' a bitmap's pixels, the lowest row first, 32 bits each (color times alpha when mClear)
Private mClear As Boolean         ' it has pixels that are not wholly solid
Private mShared As Boolean        ' the handle is Windows' own: not to be given back
Private mPixW As Long             ' its size in pixels
Private mPixH As Long
Private mWide As Long             ' and in hundredths of a millimeter
Private mHigh As Long
Private mFile() As Byte           ' the file it came from
Private mFileSize As LongLong
Private mEntry As LongLong        ' an icon's: where its part of that file is told of
Private mInDc As LongLong         ' the context it is selected into, 0 for none
Private mKeep As Boolean

Private Sub Class_Initialize()
    mKind = -1
End Sub

Private Sub Class_Terminate()
    If mHandle = 0 Or mShared Then Exit Sub
    Select Case mKind
    Case 1: Win32.DeleteObject mHandle
    Case 2: Win32.DeleteMetaFile mHandle
    Case 3: Win32.DestroyIcon mHandle
    Case 4: Win32.DeleteEnhMetaFile mHandle
    End Select
End Sub

' ---------------------------------------------------------------- for std-lib

' An empty picture.
Friend Sub TakeNone()
    mKind = 0
End Sub

' The bytes of a picture file. X, Y: the size of the icon that is wanted, 0 for the usual one; Depth: its colors as
' LoadPictureColorConstants. Scaled: an icon becomes as large as is wanted. False when they are no picture.
Friend Function Take(ByVal P As LongLong, ByVal N As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Depth As Long, _
    Optional ByVal Scaled As Boolean) As Boolean
    Dim r As Raster
    Select Case PictureKind(P, N)
    Case 0
        Exit Function
    Case 1 To 4
        If Not Decode(P, N, r) Then Exit Function
        MakeBitmap r
        RasterFree r
        If mHandle = 0 Then Exit Function
    Case 5, 6
        If X = 0 Then X = 32 * ScreenDpi() \ 96
        If Y = 0 Then Y = X
        If Not MakeIcon(P, N, X, Y, Depth, Scaled) Then Exit Function
    Case 7
        MetaPlayer = AddressOf PlayMeta
        mKind = 2
        mHandle = Win32.SetMetaFileBitsEx(N - 22, P + 22)
        If mHandle = 0 Then Exit Function
        mWide = MetaSize(MemInteger(P + 10) - CLng(MemInteger(P + 6)), MemInteger(P + 14) And 65535)
        mHigh = MetaSize(MemInteger(P + 12) - CLng(MemInteger(P + 8)), MemInteger(P + 14) And 65535)
    Case 8
        MetaPlayer = AddressOf PlayMeta
        mKind = 4
        mHandle = Win32.SetEnhMetaFileBits(N, P)
        If mHandle = 0 Then Exit Function
        mWide = Abs(MemLong(P + 32) - MemLong(P + 24))           ' rclFrame
        mHigh = Abs(MemLong(P + 36) - MemLong(P + 28))
    End Select
    If mKind = 2 Or mKind = 4 Then
        mPixW = ToPix(mWide): mPixH = ToPix(mHigh)
    Else
        mWide = ToMetric(mPixW): mHigh = ToMetric(mPixH)
    End If
    ReDim mFile(0 To N - 1)
    MemCopy VarPtr(mFile(0)), P, N
    mFileSize = N
    Take = True
End Function

' A bitmap in memory that is drawn on, selected into Dc.
Friend Sub TakeImage(ByVal Bitmap As LongLong, ByVal Bits As LongLong, ByVal Wide As Long, ByVal High As Long, ByVal Dc As LongLong)
    mKind = 1: mHandle = Bitmap: mBits = Bits: mInDc = Dc
    mPixW = Wide: mPixH = High
    mWide = ToMetric(Wide): mHigh = ToMetric(High)
End Sub

' A picture that does not change by itself: this one, or a copy when it is being drawn on.
Friend Function Still() As StdPicture
    Dim r As Raster, p As StdPicture
    If mInDc = 0 Then Set Still = Me: Exit Function
    Set p = New StdPicture
    PixelsNow r
    p.TakePixels r
    RasterFree r
    Set Still = p
End Function

Friend Sub TakePixels(R As Raster)
    MakeBitmap R
    mWide = ToMetric(mPixW): mHigh = ToMetric(mPixH)
End Sub

' Solid pixels, 32 bits each, the lowest row first.
Friend Sub TakeRows(ByVal P As LongLong, ByVal Wide As Long, ByVal High As Long)
    NewBitmap Wide, High
    If mHandle = 0 Then RaiseNumber 7
    MemCopy mBits, P, Wide * CLngLng(High) * 4
    mWide = ToMetric(mPixW): mHigh = ToMetric(mPixH)
End Sub

Private Sub PixelsNow(R As Raster)
    Dim y As Long
    Win32.GdiFlush
    If Not RasterMake(R, mPixW, mPixH, False) Then FormError 481
    R.Depth = 24
    For y = 0 To mPixH - 1
        MemCopy R.Bits + y * CLngLng(mPixW) * 4, mBits + (mPixH - 1 - y) * CLngLng(mPixW) * 4, mPixW * 4^
    Next
End Sub

' It is not selected any more.
Friend Sub Released()
    mInDc = 0
End Sub

' An icon of Windows' own.
Friend Sub TakeIcon(ByVal Icon As LongLong, ByVal Size As Long)
    mKind = 3: mHandle = Icon: mShared = True
    mPixW = Size: mPixH = Size
    mWide = ToMetric(Size): mHigh = mWide
End Sub

Friend Property Get PixW() As Long
    PixW = mPixW
End Property

Friend Property Get PixH() As Long
    PixH = mPixH
End Property

' Nothing shows through it.
Friend Property Get FillsAll() As Boolean
    FillsAll = mKind = 1 And Not mClear
End Property

Friend Property Get IsEmpty() As Boolean
    IsEmpty = mKind <= 0
End Property

#If GtkControls Then
' The pixel of a pointer that points; of an icon the middle.
Friend Sub HotSpot(ByRef X As Long, ByRef Y As Long)
    X = mPixW \ 2: Y = mPixH \ 2
    If mFileSize < 22 Then Exit Sub
    If mFile(2) = 2 Then X = MemInteger(VarPtr(mFile(10))): Y = MemInteger(VarPtr(mFile(12)))
    If X >= mPixW Or Y >= mPixH Or X < 0 Or Y < 0 Then X = 0: Y = 0
End Sub
#End If

' The icon of its file nearest to a size, for the corner of a window or the like: the caller gives it back with DestroyIcon.
Friend Function IconOf(ByVal Size As Long) As LongLong
    Dim s As Long
    If mKind <> 3 Or mFileSize = 0 Then Exit Function
    IconOf = IconAt(VarPtr(mFile(0)), Nearest(VarPtr(mFile(0)), mFileSize, Size, Size, 0, s), Size, Size)
End Function

Private Function ToMetric(ByVal Pixels As Long) As Long
    ToMetric = Int(Pixels * 2540# / ScreenDpi() + 0.5)
End Function

Private Function ToPix(ByVal Metric As Double) As Long
    ToPix = Int(Metric * ScreenDpi() / 2540 + 0.5)
End Function

Private Function MetaSize(ByVal Units As Long, ByVal Inch As Long) As Long
    If Inch = 0 Then Inch = 96
    MetaSize = Int(Abs(Units) * 2540# / Inch + 0.5)
End Function

Private Sub NewBitmap(ByVal Wide As Long, ByVal High As Long)
    Dim h(0 To 9) As Long, dc As LongLong
    h(0) = 40: h(1) = Wide: h(2) = High: h(3) = &H200001         ' BITMAPINFOHEADER: a plane, 32 bits
    dc = Win32.GetDC(0)
    mHandle = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(mBits), 0, 0)
    Win32.ReleaseDC 0, dc
    If mHandle <> 0 Then mKind = 1: mPixW = Wide: mPixH = High
End Sub

Private Sub MakeBitmap(R As Raster)
    Dim y As Long, x As LongLong, s As LongLong, d As LongLong, a As Long
    NewBitmap R.Wide, R.High
    If mHandle = 0 Then Exit Sub
    mClear = R.Clear
    For y = 0 To R.High - 1
        s = R.Bits + y * CLngLng(R.Wide) * 4
        d = mBits + (R.High - 1 - y) * CLngLng(R.Wide) * 4
        MemCopy d, s, R.Wide * 4^
        If mClear Then
            For x = d To d + (R.Wide - 1) * 4^ Step 4
                a = MemByte(x + 3)
                If a = 0 Then
                    MemLong(x) = 0
                ElseIf a < 255 Then
                    MemByte(x) = (MemByte(x) * a + 127) \ 255
                    MemByte(x + 1) = (MemByte(x + 1) * a + 127) \ 255
                    MemByte(x + 2) = (MemByte(x + 2) * a + 127) \ 255
                End If
            Next
        End If
    Next
End Sub

Private Function MakeIcon(ByVal P As LongLong, ByVal N As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Depth As Long, _
    ByVal Scaled As Boolean) As Boolean
    Dim size As Long
    mEntry = Nearest(P, N, X, Y, Depth, size)
    If Not Scaled Then X = size And 65535: Y = size \ 65536
    mHandle = IconAt(P, mEntry, X, Y)
    If mHandle = 0 Then Exit Function
    mKind = 3: mPixW = X: mPixH = Y
    MakeIcon = True
End Function

' The icon in the file at P that is nearest to a size, and of those the one with the most colors (Depth 1: two, 2: sixteen): where in the file
' it is told of, 0 for none. Size: its own size, width + 65536 * height.
Private Function Nearest(ByVal P As LongLong, ByVal N As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Depth As Long, ByRef Size As Long) As LongLong
    Dim i As Long, count As Long, e As LongLong, w As Long, h As Long, b As Long, far As Long, best As Long, bestBits As Long
    Dim at As LongLong, room As LongLong
    count = MemInteger(P + 4) And 65535
    If N < 6 + count * 16^ Then Exit Function
    best = 2147483647
    For i = 0 To count - 1
        e = P + 6 + i * 16
        w = MemByte(e): If w = 0 Then w = 256
        h = MemByte(e + 1): If h = 0 Then h = 256
        at = MemLong(e + 12) And &HFFFFFFFF^: room = MemLong(e + 8) And &HFFFFFFFF^
        If room >= 40 And at + room <= N Then
            b = 32
            If MemLong(P + at) = 40 Then b = MemInteger(P + at + 14)
            far = Abs(w - X) + Abs(h - Y)
            If Depth = 1 And b <> 1 Then far = far + 1000
            If Depth = 2 And b <> 4 Then far = far + 1000
            far = far * 2 - (w < X)
            If far < best Or far = best And b > bestBits Then
                best = far: bestBits = b: Nearest = e - P
                Size = w + h * 65536
            End If
        End If
    Next
End Function

' That icon, X pixels wide and Y high.
Private Function IconAt(ByVal P As LongLong, ByVal Entry As LongLong, ByVal X As Long, ByVal Y As Long) As LongLong
    Dim at As LongLong, room As LongLong, data() As Byte
    If Entry = 0 Then Exit Function
    at = P + MemLong(P + Entry + 12): room = MemLong(P + Entry + 8)
    If MemInteger(P + 2) = 2 Then                                 ' a cursor
        ReDim data(0 To room + 3)                                 ' the place that points comes first
        MemInteger(VarPtr(data(0))) = MemInteger(P + Entry + 4)
        MemInteger(VarPtr(data(0)) + 2) = MemInteger(P + Entry + 6)
        MemCopy VarPtr(data(0)) + 4, at, room
        IconAt = Win32.CreateIconFromResourceEx(VarPtr(data(0)), room + 4, 0, &H30000, X, Y, 0)
    Else
        IconAt = Win32.CreateIconFromResourceEx(at, room, 1, &H30000, X, Y, 0)
    End If
End Function

' Windows has a bitmap in one device context at a time, and another thread is drawing with this one just now: another one with the same pixels goes into Dc.
Private Sub Lend(ByVal Dc As LongLong, Old As LongLong, Lent As LongLong)
    Dim b(0 To 9) As Long, bits As LongLong
    b(0) = 40: b(1) = mPixW: b(2) = mPixH: b(3) = &H200001
    Lent = Win32.CreateDIBSection(Dc, VarPtr(b(0)), 0, VarPtr(bits), 0, 0)
    If Lent <> 0 Then MemCopy bits, mBits, mPixW * CLngLng(mPixH) * 4
    Old = Win32.SelectObject(Dc, Lent)
End Sub

' Draws the part SX, SY, SW, SH (pixels of it) as W x H pixels at X, Y; sizes below 0 turn it round.
Friend Sub Draw(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, _
    ByVal SX As Long, ByVal SY As Long, ByVal SW As Long, ByVal SH As Long, ByVal Rop As Long)
    Dim src As LongLong, old As LongLong, was As Long, bits As LongLong, play As MetaPlay, lent As LongLong
    Select Case mKind
    Case 1
        src = mInDc
        If src = 0 Then
            src = Win32.CreateCompatibleDC(Dc)
            old = Win32.SelectObject(src, mHandle)
            If ProjectCarried Then
                If old = 0 Then Lend src, old, lent
            End If
        End If
        If mClear Then
            Blend Dc, X, Y, W, H, src, SX, SY, SW, SH, Rop
        ElseIf W = SW And H = SH And W > 0 And H > 0 Then
            Win32.BitBlt Dc, X, Y, W, H, src, SX, SY, Rop
        Else
            was = Win32.SetStretchBltMode(Dc, 3)                  ' COLORONCOLOR
            Win32.StretchBlt Dc, X, Y, W, H, src, SX, SY, SW, SH, Rop
            Win32.SetStretchBltMode Dc, was
        End If
        If mInDc = 0 Then
            Win32.SelectObject src, old
            Win32.DeleteDC src
            If ProjectCarried Then If lent <> 0 Then Win32.DeleteObject lent
        End If
    Case 3
        If W >= 0 And H >= 0 And Win32.GetDeviceCaps(Dc, 2) = 1 Then       ' TECHNOLOGY: a display (nothing comes on a printer)
            Win32.DrawIconEx Dc, X, Y, mHandle, W, H, 0, 0, 3     ' DI_NORMAL
        Else
            old = IconPixels(bits)
            src = Win32.CreateCompatibleDC(Dc)
            Win32.SelectObject src, old
            Blend Dc, X, Y, W, H, src, 0, 0, mPixW, mPixH, vbSrcCopy
            Win32.DeleteDC src
            Win32.DeleteObject old
        End If
    Case 2, 4
        If SW = 0 Or SH = 0 Then Exit Sub
        play.Dc = Dc: play.Handle = mHandle: play.X = X: play.Y = Y: play.W = W: play.H = H
        play.Left = X - SX * CDbl(W) / SW: play.Top = Y - SY * CDbl(H) / SH
        play.Wide = mPixW * CDbl(W) / SW: play.High = mPixH * CDbl(H) / SH
        ObjDefault MetaPlayer, mKind, VarPtr(play)
    End Select
End Sub

' The whole picture in its own size. Mask: the color of a bitmap that is clear, -1 for none. Faded: only its shape, as on a button
' that is off.
Friend Sub DrawOn(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Mask As Long, ByVal Faded As Boolean)
    Dim b(0 To 9) As Long, bits As LongLong, made As LongLong, tmp As LongLong, old As LongLong, i As LongLong, n As LongLong, k As Long
    If mKind <= 0 Then Exit Sub
    If Not Faded And (Mask < 0 Or mKind <> 1) Then Draw Dc, X, Y, mPixW, mPixH, 0, 0, mPixW, mPixH, &HCC0020: Exit Sub
    n = mPixW * CLngLng(mPixH)
    b(0) = 40: b(1) = mPixW: b(2) = mPixH: b(3) = &H200001
    made = Win32.CreateDIBSection(Dc, VarPtr(b(0)), 0, VarPtr(bits), 0, 0)
    If made = 0 Then Exit Sub
    tmp = Win32.CreateCompatibleDC(Dc)
    old = Win32.SelectObject(tmp, made)
    If Faded Then
        For i = 0 To n - 1: MemLong(bits + i * 4) = &HFFFFFF: Next
        DrawOn tmp, 0, 0, Mask, False
        Win32.GdiFlush
        ' its dark places in grey, with light under their lower right edge
        For i = bits To bits + (n - 1) * 4 Step 4
            k = MemLong(i) And &HFFFFFF
            If (k And 255) + (k \ 256 And 255) + (k \ 65536 And 255) < 383 Then MemLong(i) = &HFF000000 Else MemLong(i) = 0
        Next
        Ink bits, n, Win32.GetSysColor(20)                                   ' COLOR_3DHILIGHT
        Win32.GdiAlphaBlend Dc, X + 1, Y + 1, mPixW - 1, mPixH - 1, tmp, 0, 0, mPixW - 1, mPixH - 1, &H1FF0000
        Ink bits, n, Win32.GetSysColor(16)                                   ' COLOR_3DSHADOW
        Win32.GdiAlphaBlend Dc, X, Y, mPixW, mPixH, tmp, 0, 0, mPixW, mPixH, &H1FF0000
        Win32.SelectObject tmp, old
    Else
        Win32.GdiFlush
        MemCopy bits, mBits, n * 4
        Mask = Swapped(Mask)
        For i = bits To bits + (n - 1) * 4 Step 4
            If (MemLong(i) And &HFFFFFF) = Mask Then
                MemLong(i) = 0
            ElseIf Not mClear Then
                MemLong(i) = MemLong(i) Or &HFF000000
            End If
        Next
        Win32.GdiAlphaBlend Dc, X, Y, mPixW, mPixH, tmp, 0, 0, mPixW, mPixH, &H1FF0000
        Win32.SelectObject tmp, old
    End If
    Win32.DeleteDC tmp
    Win32.DeleteObject made
End Sub

' A color of Windows as a pixel.
Private Function Swapped(ByVal Color As Long) As Long
    Swapped = (Color And 255) * 65536 Or (Color And 65280) Or (Color \ 65536 And 255)
End Function

' Every solid pixel gets this color.
Private Sub Ink(ByVal Bits As LongLong, ByVal N As LongLong, ByVal Color As Long)
    Dim i As LongLong
    Win32.GdiFlush
    Color = Swapped(Color) Or &HFF000000
    For i = Bits To Bits + (N - 1) * 4 Step 4
        If MemLong(i) <> 0 Then MemLong(i) = Color
    Next
End Sub

' A bitmap with clear pixels: what is behind shows through them. Src has it selected.
Private Sub Blend(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Src As LongLong, _
    ByVal SX As Long, ByVal SY As Long, ByVal SW As Long, ByVal SH As Long, ByVal Rop As Long)
    Dim b(0 To 9) As Long, bits As LongLong, made As LongLong, tmp As LongLong, old As LongLong, wide As Long, high As Long, s As LongLong
    wide = Abs(W): high = Abs(H)
    If wide = 0 Or high = 0 Then Exit Sub
    ' the part in its new size, by itself
    b(0) = 40: b(1) = wide: b(2) = high: b(3) = &H200001
    made = Win32.CreateDIBSection(Dc, VarPtr(b(0)), 0, VarPtr(bits), 0, 0)
    If made = 0 Then Exit Sub
    tmp = Win32.CreateCompatibleDC(Dc)
    old = Win32.SelectObject(tmp, made)
    Win32.SetStretchBltMode tmp, 3
    Win32.StretchBlt tmp, IIf(W < 0, wide - 1, 0), IIf(H < 0, high - 1, 0), W, H, Src, SX, SY, SW, SH, &HCC0020
    If W < 0 Then X = X + W + 1
    If H < 0 Then Y = Y + H + 1
    If Rop <> &HCC0020 Then
        ' the operation, on what is there now; then the solid pixels of the result count
        Mix Dc, X, Y, wide, high, tmp, bits, Rop
    Else
        Win32.GdiAlphaBlend Dc, X, Y, wide, high, tmp, 0, 0, wide, high, &H1FF0000     ' AC_SRC_OVER, 255, AC_SRC_ALPHA
    End If
    Win32.SelectObject tmp, old
    Win32.DeleteDC tmp
    Win32.DeleteObject made
End Sub

Private Sub Mix(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Src As LongLong, _
    ByVal Bits As LongLong, ByVal Rop As Long)
    Dim b(0 To 9) As Long, there As LongLong, made As LongLong, tmp As LongLong, old As LongLong, i As LongLong, a As Long
    b(0) = 40: b(1) = Wide: b(2) = High: b(3) = &H200001
    made = Win32.CreateDIBSection(Dc, VarPtr(b(0)), 0, VarPtr(there), 0, 0)
    If made = 0 Then Exit Sub
    tmp = Win32.CreateCompatibleDC(Dc)
    old = Win32.SelectObject(tmp, made)
    Win32.BitBlt tmp, 0, 0, Wide, High, Dc, X, Y, &HCC0020
    Win32.BitBlt tmp, 0, 0, Wide, High, Src, 0, 0, Rop
    Win32.GdiFlush
    For i = 0 To Wide * CLngLng(High) - 1
        a = MemByte(Bits + i * 4 + 3)
        If a = 0 Then
            MemLong(there + i * 4) = 0
        Else
            MemByte(there + i * 4) = MemByte(there + i * 4) * a \ 255
            MemByte(there + i * 4 + 1) = MemByte(there + i * 4 + 1) * a \ 255
            MemByte(there + i * 4 + 2) = MemByte(there + i * 4 + 2) * a \ 255
            MemByte(there + i * 4 + 3) = a
        End If
    Next
    Win32.GdiAlphaBlend Dc, X, Y, Wide, High, tmp, 0, 0, Wide, High, &H1FF0000
    Win32.SelectObject tmp, old
    Win32.DeleteDC tmp
    Win32.DeleteObject made
End Sub

' SavePicture: the file for it. Icons and metafiles keep their own bytes, all others become a bitmap file.
Friend Sub FileBytes(Bytes() As Byte)
    Dim r As Raster
    If mKind <= 0 Then RaiseNumber 380
    If mFileSize > 0 And (mKind > 1 Or mKeep) Then
        Bytes = mFile
        Exit Sub
    End If
    If mKind = 3 Then
        IconBytes Bytes
        Exit Sub
    End If
    If mFileSize > 0 Then
        If Not Decode(VarPtr(mFile(0)), mFileSize, r) Then FormError 481
        If r.Index <> 0 Then r.Clear = False
    Else
        PixelsNow r
    End If
    EncodeBmp r, Bytes
    RasterFree r
End Sub

' For other programs: a BITMAPINFOHEADER and the pixels, 32 bits each, white where it is clear.
Friend Sub SolidDib(Bytes() As Byte)
    Dim h(0 To 9) As Long, dc As LongLong, made As LongLong, bits As LongLong, old As LongLong, i As LongLong, n As LongLong
    n = mPixW * CLngLng(mPixH) * 4
    h(0) = 40: h(1) = mPixW: h(2) = mPixH: h(3) = &H200001: h(5) = n
    dc = Win32.CreateCompatibleDC(0)
    made = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    If made = 0 Then Win32.DeleteDC dc: RaiseNumber 7
    old = Win32.SelectObject(dc, made)
    For i = bits To bits + n - 4 Step 4: MemLong(i) = &HFFFFFF: Next
    Draw dc, 0, 0, mPixW, mPixH, 0, 0, mPixW, mPixH, &HCC0020
    Win32.GdiFlush
    For i = bits To bits + n - 4 Step 4: MemLong(i) = MemLong(i) And &HFFFFFF: Next
    ReDim Bytes(0 To n + 39)
    MemCopy VarPtr(Bytes(0)), VarPtr(h(0)), 40
    MemCopy VarPtr(Bytes(40)), bits, n
    Win32.SelectObject dc, old
    Win32.DeleteDC dc
    Win32.DeleteObject made
End Sub

' And the picture with its opacity: a PNG file in a new block of N bytes, 0 when nothing shows through it. A PNG file that it came from stays as it is.
Friend Function ClearPng(ByRef N As LongLong) As LongLong
    Dim r As Raster, p As LongLong, size As LongLong, ok As Boolean
    If mKind <> 3 And Not (mKind = 1 And mClear) Then Exit Function
    If mFileSize > 0 Then
        p = VarPtr(mFile(0)): size = mFileSize
        If mKind = 3 Then
            size = MemLong(p + mEntry + 8): p = p + MemLong(p + mEntry + 12)
            ok = IconPart(p, size, r)
        ElseIf PictureKind(p, size) = 3 Then
            ok = True: r.Clear = True
        Else
            ok = Decode(p, size, r)
        End If
    End If
    If Not ok Then size = 0: FromShown r
    If r.Clear Then
        If PictureKind(p, size) = 3 Then
            N = size
            ClearPng = MemAlloc(N)
            MemCopy ClearPng, p, N
        Else
            ClearPng = EncodePng(r.Bits, r.Wide, r.High, 4, r.Wide * 4^, N)
        End If
    End If
    RasterFree r
End Function

' The pixels of the icon that the N bytes at P of its file are, as they stand there. False when it is shown in another size.
Private Function IconPart(ByVal P As LongLong, ByVal N As LongLong, R As Raster) As Boolean
    Dim b() As Byte, f As LongLong, at As LongLong, mask As LongLong, x As Long, y As Long, w As Long, bits As Long, soft As Boolean, d As LongLong
    If PictureKind(P, N) = 3 Then
        If Decode(P, N, R) Then IconPart = R.Wide = mPixW And R.High = mPixH
        If Not IconPart Then RasterFree R: R.Clear = False
        Exit Function
    End If
    If MemLong(P + 4) <> mPixW Or MemLong(P + 8) <> mPixH * 2 Then Exit Function
    If Not DibFile(P, N, b) Then Exit Function
    f = VarPtr(b(0))
    MemLong(f + 22) = mPixH                                       ' (it counts the mask too)
    If Not Decode(f, N + 14, R) Then Exit Function
    w = mPixW: bits = MemInteger(f + 28)
    at = f + MemLong(f + 10)
    mask = at + ((w * CLngLng(bits) + 31) \ 32) * 4 * mPixH
    If bits = 32 Then
        For d = at + 3 To mask - 1 Step 4
            If MemByte(d) <> 0 Then soft = True: Exit For
        Next
    End If
    If Not soft And mask + ((w + 31) \ 32) * 4^ * mPixH > f + N + 14 Then IconPart = True: Exit Function      ' (some files have no mask)
    For y = 0 To mPixH - 1
        d = R.Bits + (mPixH - 1 - y) * 4^ * w
        For x = 0 To w - 1
            If soft Then
                MemByte(d + 3) = MemByte(at + 3)
                If MemByte(d + 3) < 255 Then R.Clear = True
            ElseIf (MemByte(mask + x \ 8) And ShiftLeft(1, 7 - (x And 7))) <> 0 Then
                ' the ground, or what is behind turned round: then as on white
                If (MemLong(d) And &HFFFFFF) = 0 Then MemLong(d) = 0: R.Clear = True Else MemLong(d) = MemLong(d) Xor &HFFFFFF
            End If
            d = d + 4: at = at + 4
        Next
        mask = mask + ((w + 31) \ 32) * 4
    Next
    IconPart = True
End Function

' The pixels as they are drawn, when there is no file of them.
Private Sub FromShown(R As Raster)
    Dim bits As LongLong, bmp As LongLong, x As Long, y As Long, s As LongLong, d As LongLong
    Win32.GdiFlush
    If mKind = 3 Then bmp = IconPixels(bits) Else bits = mBits
    If Not RasterMake(R, mPixW, mPixH, False) Then FormError 481
    d = R.Bits
    For y = mPixH - 1 To 0 Step -1
        s = bits + y * 4^ * mPixW
        For x = 1 To mPixW
            MemLong(d) = Unmixed(MemLong(s))
            If MemByte(d + 3) < 255 Then R.Clear = True
            s = s + 4: d = d + 4
        Next
    Next
    If bmp <> 0 Then Win32.DeleteObject bmp
End Sub

' A pixel whose colors are times alpha, with its own ones.
Private Function Unmixed(ByVal Pixel As Long) As Long
    Dim a As Long, c As Long, k As LongLong
    a = MemByte(VarPtr(Pixel) + 3)
    If a = 0 Then Exit Function
    Unmixed = Pixel
    If a = 255 Then Exit Function
    For k = 0 To 2
        c = (MemByte(VarPtr(Pixel) + k) * 255& + a \ 2) \ a
        If c > 255 Then c = 255
        MemByte(VarPtr(Unmixed) + k) = c
    Next
End Function

' The icon as a bitmap of its own size, color times alpha: what it draws on black and on white tells its colors and how clear they are.
Private Function IconPixels(ByRef Pixels As LongLong) As LongLong
    Dim b(0 To 9) As Long, bits(0 To 1) As LongLong, made(0 To 1) As LongLong, dc As LongLong, old As LongLong, i As LongLong, k As Long, n As LongLong, a As Long
    n = mPixW * CLngLng(mPixH)
    b(0) = 40: b(1) = mPixW: b(2) = mPixH: b(3) = &H200001
    dc = Win32.CreateCompatibleDC(0)
    For k = 0 To 1
        made(k) = Win32.CreateDIBSection(dc, VarPtr(b(0)), 0, VarPtr(bits(k)), 0, 0)
        If k = 1 Then
            For i = 0 To n - 1: MemLong(bits(1) + i * 4) = &HFFFFFF: Next
        End If
        old = Win32.SelectObject(dc, made(k))
        Win32.DrawIconEx dc, 0, 0, mHandle, mPixW, mPixH, 0, 0, 3
        Win32.SelectObject dc, old
    Next
    Win32.GdiFlush
    For i = 0 To n - 1
        a = 255 - MemByte(bits(1) + i * 4 + 1) + MemByte(bits(0) + i * 4 + 1)
        If a > 255 Then a = 255
        MemByte(bits(0) + i * 4 + 3) = a
    Next
    Win32.DeleteDC dc
    Win32.DeleteObject made(1)
    Pixels = bits(0)
    IconPixels = made(0)
End Function

' The file of an icon that came without one.
Private Sub IconBytes(Bytes() As Byte)
    Dim bits As LongLong, bmp As LongLong, i As LongLong, n As LongLong, p As LongLong, c As Long
    n = mPixW * CLngLng(mPixH)
    bmp = IconPixels(bits)
    c = ((mPixW + 31) \ 32) * 4 * mPixH                           ' the mask: all 0
    ReDim Bytes(0 To 62 + n * 4 + c - 1)
    p = VarPtr(Bytes(0))
    MemLong(p) = &H10000: MemInteger(p + 4) = 1
    MemByte(p + 6) = mPixW And 255: MemByte(p + 7) = mPixH And 255
    MemInteger(p + 10) = 1: MemInteger(p + 12) = 32
    MemLong(p + 14) = 40 + n * 4 + c: MemLong(p + 18) = 22
    p = p + 22
    MemLong(p) = 40: MemLong(p + 4) = mPixW: MemLong(p + 8) = mPixH * 2: MemLong(p + 12) = &H200001
    p = p + 40
    For i = 0 To n - 1: MemLong(p + i * 4) = Unmixed(MemLong(bits + i * 4)): Next
    Win32.DeleteObject bmp
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Handle() As LongPtr
Attribute Handle.VB_UserMemId = 0
    Handle = mHandle
End Property

' Palettes are of screens with 256 colors: there is never one.
Public Property Get hPal() As LongPtr
End Property

Public Property Let hPal(ByVal NewPalette As LongPtr)
End Property

Public Property Get Type() As Integer
    Type = mKind
End Property

Public Property Get Width() As Long
    Width = mWide
End Property

Public Property Get Height() As Long
    Height = mHigh
End Property

' The place in pixels, the part in hundredths of a millimeter from the bottom up.
Public Sub Render(ByVal hDC As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, _
    ByVal xSrc As Long, ByVal ySrc As Long, ByVal cxSrc As Long, ByVal cySrc As Long, ByVal prcWBounds As LongPtr)
    If mKind <= 0 Then Exit Sub
    Draw hDC, X, Y, cx, cy, ToPix(xSrc), mPixH - ToPix(ySrc), ToPix(cxSrc), -ToPix(cySrc), &HCC0020
End Sub

Public Property Get CurDC() As LongPtr
    CurDC = mInDc
End Property

' Selects a bitmap into a device context of the caller; what was there comes back.
Public Sub SelectPicture(ByVal hDCIn As LongPtr, ByRef phDCOut As LongPtr, ByRef phBmpOut As LongPtr)
    If mKind <> 1 Then RaiseNumber 5
    phDCOut = mInDc
    phBmpOut = Win32.SelectObject(hDCIn, mHandle)
    mInDc = hDCIn
End Sub

' True: SavePicture and SaveAsFile write the bytes of the file that it was loaded from.
Public Property Get KeepOriginalFormat() As Boolean
    KeepOriginalFormat = mKeep
End Property

Public Property Let KeepOriginalFormat(ByVal NewKeep As Boolean)
    mKeep = NewKeep
End Property

' The program has drawn on the bitmap itself: its file is not what it shows any more.
Public Sub PictureChanged()
    If mKind = 1 Then mFileSize = 0: Erase mFile
End Sub

' 1: any size looks good; 2: what is behind can show through.
Public Property Get Attributes() As Long
    Select Case mKind
    Case 1: If mClear Then Attributes = 2
    Case 2, 4: Attributes = 3
    Case 3: Attributes = 2
    End Select
End Property

' The container has the bitmap in this device context.
Public Sub SetHdc(ByVal hDC As LongPtr)
    mInDc = hDC
End Sub

' Writes the file that SavePicture would make to a stream: pstm is the address of an object with IStream (or ISequentialStream) of COM. pcbSize gets
' its size in bytes; an empty picture writes nothing. fSaveMemCopy makes no difference, as in VB6.
Public Sub SaveAsFile(ByVal pstm As LongPtr, ByVal fSaveMemCopy As Boolean, ByRef pcbSize As Long)
    Dim b() As Byte, hr As Long, n As Long
    If mKind <= 0 Then Exit Sub
    pcbSize = 0
    If pstm = 0 Then RaiseNumber &H80004003
    FileBytes b
    hr = ComCall(pstm, 4, VarPtr(b(0)), UBound(b) + 1, VarPtr(n))      ' Write
    If hr < 0 Then RaiseNumber hr
    pcbSize = n
End Sub
