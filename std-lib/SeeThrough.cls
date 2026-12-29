VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SeeThrough"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The shape of a UserControl with BackStyle 0 (compiler/DESIGN.md "UserControls"): the area of its MaskPicture, which has its background, and what
' was painted, for HitBehavior 2. What is behind it shows everywhere else: its container draws under it first.
Option Explicit

Private mRegion As LongLong       ' of the mask, 0: there is none
Private mWide As Long             ' the mask's size
Private mHigh As Long
Private mIn() As Byte             ' 1: in the mask, by row and column

Private mSeen() As Byte           ' 1: something was painted there
Private mSeenW As Long
Private mSeenH As Long
Private mBefore As LongLong       ' its pixels before that, of the area at mAt
Private mAt(0 To 3) As Long

Private Sub Class_Terminate()
    If mRegion <> 0 Then Win32.DeleteObject mRegion
    If mBefore <> 0 Then MemFree mBefore
End Sub

Friend Property Get Region() As LongLong
    Region = mRegion
End Property

' The mask is where Picture has another color than Color.
Friend Sub Take(ByVal Picture As StdPicture, ByVal Color As Long)
    Dim bits As LongLong, i As LongLong, back As Long
    If mRegion <> 0 Then Win32.DeleteObject mRegion: mRegion = 0
    mWide = 0: mHigh = 0
    If Picture Is Nothing Then Exit Sub
    If Picture.IsEmpty Then Exit Sub
    mWide = Picture.PixW: mHigh = Picture.PixH
    Color = RealColor(Color)
    bits = PixelsOf(Picture, Color)
    back = (Color And 65280) Or (Color And 255) * 65536 Or (Color \ 65536)
    ReDim mIn(0 To CLngLng(mWide) * mHigh - 1)
    For i = 0 To UBound(mIn)
        If (MemLong(bits + i * 4) And &HFFFFFF) <> back Then mIn(i) = 1
    Next
    MemFree bits
    mRegion = Built(0, mHigh - 1)
End Sub

' Its pixels, from the top left on, over the color Under (MemAlloc).
Private Function PixelsOf(ByVal Picture As StdPicture, ByVal Under As Long) As LongLong
    Dim dc As LongLong, bmp As LongLong, first As LongLong, bits As LongLong, r(0 To 3) As Long, brush As LongLong
    dc = NewMemory(mWide, mHigh, bmp, bits, first)
    r(2) = mWide: r(3) = mHigh
    brush = Win32.CreateSolidBrush(Under)
    Win32.FillRect dc, VarPtr(r(0)), brush
    Win32.DeleteObject brush
    Picture.Draw dc, 0, 0, mWide, mHigh, 0, 0, mWide, mHigh, vbSrcCopy
    Win32.GdiFlush
    PixelsOf = MemAlloc(CLngLng(mWide) * mHigh * 4)
    MemCopy PixelsOf, bits, CLngLng(mWide) * mHigh * 4
    Win32.SelectObject dc, first
    Win32.DeleteDC dc
    Win32.DeleteObject bmp
End Function

' A bitmap in memory in a context of its own, its first row on top.
Private Function NewMemory(ByVal Wide As Long, ByVal High As Long, ByRef Bmp As LongLong, ByRef Bits As LongLong, ByRef First As LongLong) As LongLong
    Dim dc As LongLong, h(0 To 9) As Long      ' BITMAPINFOHEADER
    h(0) = 40: h(1) = Wide: h(2) = -High: h(3) = &H200001
    dc = Win32.GetDC(0)
    NewMemory = Win32.CreateCompatibleDC(dc)
    Bmp = Win32.CreateDIBSection(dc, VarPtr(h(0)), 0, VarPtr(Bits), 0, 0)
    Win32.ReleaseDC 0, dc
    If Bmp = 0 Then Win32.DeleteDC NewMemory: FormError 480
    First = Win32.SelectObject(NewMemory, Bmp)
End Function

' The region of the rows Top to Bottom.
Private Function Built(ByVal Top As Long, ByVal Bottom As Long) As LongLong
    Dim x As Long, from As Long, other As LongLong, at As LongLong
    If Top < Bottom Then
        Built = Built(Top, (Top + Bottom) \ 2)
        other = Built((Top + Bottom) \ 2 + 1, Bottom)
        Win32.CombineRgn Built, Built, other, 2                       ' RGN_OR
        Win32.DeleteObject other
        Exit Function
    End If
    Built = Win32.CreateRectRgn(0, 0, 0, 0)
    at = CLngLng(Top) * mWide
    Do While x < mWide
        If mIn(at + x) = 0 Then
            x = x + 1
        Else
            from = x
            Do While x < mWide
                If mIn(at + x) = 0 Then Exit Do
                x = x + 1
            Loop
            other = Win32.CreateRectRgn(from, Top, x, Top + 1)
            Win32.CombineRgn Built, Built, other, 2
            Win32.DeleteObject other
        End If
    Loop
End Function

Friend Function InMask(ByVal X As Long, ByVal Y As Long) As Boolean
    If X >= 0 And Y >= 0 And X < mWide And Y < mHigh Then InMask = (mIn(CLngLng(Y) * mWide + X) <> 0)
End Function

' ---------------------------------------------------------------- what is painted

' The area R of Dc, of Wide x High pixels, is going to be painted, and was.
Friend Sub Before(ByVal Dc As LongLong, R() As Long, ByVal Wide As Long, ByVal High As Long)
    Dim i As Long
    If mBefore <> 0 Then MemFree mBefore: mBefore = 0
    If Wide <> mSeenW Or High <> mSeenH Then
        mSeenW = Wide: mSeenH = High
        ReDim mSeen(0 To CLngLng(Wide + 1) * (High + 1))
    End If
    For i = 0 To 3: mAt(i) = R(i): Next
    If mAt(0) < 0 Then mAt(0) = 0
    If mAt(1) < 0 Then mAt(1) = 0
    If mAt(2) > Wide Then mAt(2) = Wide
    If mAt(3) > High Then mAt(3) = High
    If mAt(2) > mAt(0) And mAt(3) > mAt(1) Then mBefore = Shot(Dc)
End Sub

' It is going to look different. (Until then what was seen counts: it is also painted over itself, after something under it.)
Friend Sub Unsee()
    If mSeenW * mSeenH > 0 Then Erase mSeen: mSeenW = 0: mSeenH = 0
End Sub

Friend Sub After(ByVal Dc As LongLong)
    Dim now As LongLong, x As Long, y As Long, i As LongLong
    If mBefore = 0 Then Exit Sub
    now = Shot(Dc)
    For y = mAt(1) To mAt(3) - 1
        For x = mAt(0) To mAt(2) - 1
            If (MemLong(now + i) And &HFFFFFF) <> (MemLong(mBefore + i) And &HFFFFFF) Then mSeen(CLngLng(y) * mSeenW + x) = 1
            i = i + 4
        Next
    Next
    MemFree now
    MemFree mBefore
    mBefore = 0
End Sub

Private Function Shot(ByVal Dc As LongLong) As LongLong
    Dim mem As LongLong, bmp As LongLong, first As LongLong, bits As LongLong, w As Long, h As Long
    w = mAt(2) - mAt(0): h = mAt(3) - mAt(1)
    mem = NewMemory(w, h, bmp, bits, first)
    Win32.BitBlt mem, 0, 0, w, h, Dc, mAt(0), mAt(1), &HCC0020
    Win32.GdiFlush
    Shot = MemAlloc(CLngLng(w) * h * 4)
    MemCopy Shot, bits, CLngLng(w) * h * 4
    Win32.SelectObject mem, first
    Win32.DeleteDC mem
    Win32.DeleteObject bmp
End Function

Friend Function WasPainted(ByVal X As Long, ByVal Y As Long) As Boolean
    If X >= 0 And Y >= 0 And X < mSeenW And Y < mSeenH Then WasPainted = (mSeen(CLngLng(Y) * mSeenW + X) <> 0)
End Function

' ---------------------------------------------------------------- the drawings of AutoRedraw

' Shows the picture in memory Source, but not where it has its background's Color.
Friend Sub Blend(ByVal Dc As LongLong, ByVal Source As LongLong, ByVal Wide As Long, ByVal High As Long, ByVal Color As Long)
    Dim mem As LongLong, bmp As LongLong, first As LongLong, bits As LongLong, src As LongLong, bmp2 As LongLong, first2 As LongLong, from As LongLong
    Dim i As LongLong, v As Long
    If Wide < 1 Or High < 1 Then Exit Sub
    Color = RealColor(Color)
    Color = (Color And 65280) Or (Color And 255) * 65536 Or (Color \ 65536)
    mem = NewMemory(Wide, High, bmp, bits, first)
    Win32.BitBlt mem, 0, 0, Wide, High, Dc, 0, 0, &HCC0020
    src = NewMemory(Wide, High, bmp2, from, first2)
    Win32.BitBlt src, 0, 0, Wide, High, Source, 0, 0, &HCC0020
    Win32.GdiFlush
    For i = 0 To CLngLng(Wide) * High - 1
        v = MemLong(from + i * 4)
        If (v And &HFFFFFF) <> Color Then MemLong(bits + i * 4) = v
    Next
    Win32.BitBlt Dc, 0, 0, Wide, High, mem, 0, 0, &HCC0020
    Win32.SelectObject src, first2
    Win32.DeleteDC src
    Win32.DeleteObject bmp2
    Win32.SelectObject mem, first
    Win32.DeleteDC mem
    Win32.DeleteObject bmp
End Sub
