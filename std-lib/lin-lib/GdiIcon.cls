VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiIcon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' An icon or a cursor: a mask of 1 bit says what stays of the ground (1), and the colors are put on that with Xor. When the pixels have alpha they are
' blended instead.
Option Explicit
Inherits GdiThing

Private mColor As GdiBitmap
Private mMask As GdiBitmap
Private mSoft As GdiBitmap        ' the colors times alpha; Nothing when the pixels have none
Private mPlain As Boolean         ' of two colors, black and white
Private mDeep As Boolean          ' of 32 bits: made smooth in another size
Private mSpotX As Long            ' the place that points
Private mSpotY As Long

Friend Property Get Kind() As Long
    Kind = 20
End Property

' From the N bytes of a resource at P: a PNG file, or a BITMAPINFOHEADER with twice the height, colors, pixels and mask. Cursor: the place that points
' comes first, two Integers. X, Y: the size that is wanted, 0 its own.
Friend Function Take(ByVal P As LongLong, ByVal N As LongLong, ByVal Cursor As Boolean, ByVal X As Long, ByVal Y As Long) As Boolean
    Dim w As Long, h As Long, spotX As Long, spotY As Long
    If P = 0 Or N < 44 Then Exit Function
    If Cursor Then
        spotX = MemInteger(P): spotY = MemInteger(P + 2)
        P = P + 4: N = N - 4
    End If
    If MemLong(P) = &H474E5089 Then
        If Not TakePng(P, N) Then Exit Function
    ElseIf Not TakeDib(P, N) Then
        Exit Function
    End If
    w = mColor.Wide: h = mColor.High
    If X <= 0 Then X = w
    If Y <= 0 Then Y = h
    If X <> w Or Y <> h Then Resize X, Y
    If Not mSoft Is Nothing Then Multiply
    mSpotX = X \ 2: mSpotY = Y \ 2
    If Cursor Then mSpotX = (2 * spotX * X + w) \ (2 * w): mSpotY = (2 * spotY * Y + h) \ (2 * h)
    Take = True
End Function

Private Function TakePng(ByVal P As LongLong, ByVal N As LongLong) As Boolean
    Dim r As Raster
    TakePng = DecodePng(P, N, r)
    If TakePng Then
        TakeRaster r.Bits, r.Wide, r.High
        Set mMask = NewMap(r.Wide, r.High, 1)
    End If
    RasterFree r
End Function

' Pixels from the top left on: blue, green, red, alpha.
Friend Sub TakeRaster(ByVal Bits As LongLong, ByVal W As Long, ByVal H As Long)
    Set mColor = NewMap(W, H, 32)
    MemCopy mColor.Memory, Bits, W * CLngLng(H) * 4
    mDeep = True
    Set mSoft = mColor
End Sub

Private Function TakeDib(ByVal P As LongLong, ByVal N As LongLong) As Boolean
    Dim w As Long, h As Long, bits As Long, colors As Long, at As LongLong, size As LongLong, m As GdiBitmap, y As Long, i As LongLong
    If MemLong(P) < 40 Or MemLong(P + 16) <> 0 Then Exit Function
    w = MemLong(P + 4): h = MemLong(P + 8) \ 2: bits = MemInteger(P + 14): colors = MemLong(P + 32)
    If w < 1 Or h < 1 Or w > 4096 Or h > 4096 Then Exit Function
    Select Case bits
    Case 1, 4, 8: If colors <= 0 Or colors > ShiftLeft(1, bits) Then colors = ShiftLeft(1, bits)
    Case 16, 24, 32: If colors < 0 Then colors = 0
    Case Else: Exit Function
    End Select
    at = P + MemLong(P) + colors * 4^
    size = ((w * CLngLng(bits) + 31) \ 32) * 4 * h
    If at + size > P + N Then Exit Function
    Set m = New GdiBitmap
    If Not m.Make(w, h, bits, True, 4) Then Exit Function
    If bits <= 8 Then m.TakeColors P + MemLong(P), colors
    MemCopy m.Memory, at, size
    Set mColor = NewMap(w, h, 32)
    For y = 0 To h - 1
        i = mColor.Row(y)
        m.ReadWords 0, y, w, i
        If bits < 24 Then
            For i = i To i + (w - 1) * 4^ Step 4: MemLong(i) = m.ColorOf(MemLong(i), 0, 0): Next
        End If
    Next
    mDeep = bits = 32
    If mDeep Then If HasAlpha() Then Set mSoft = mColor
    If bits = 1 Then mPlain = m.TableColor(0) = 0 And m.TableColor(1) = &HFFFFFF
    ' the mask comes behind the pixels (some files have none)
    Set mMask = New GdiBitmap
    If Not mMask.Make(w, h, 1, True, 4) Then Exit Function
    If at + size + mMask.Room <= P + N Then MemCopy mMask.Memory, at + size, mMask.Room
    TakeDib = True
End Function

Private Function NewMap(ByVal W As Long, ByVal H As Long, ByVal Depth As Long) As GdiBitmap
    Set NewMap = New GdiBitmap
    If Not NewMap.Make(W, H, Depth, False, 4) Then RaiseNumber 7
End Function

Private Function HasAlpha() As Boolean
    Dim i As LongLong
    For i = mColor.Memory + 3 To mColor.Memory + mColor.Room - 1 Step 4
        If MemByte(i) <> 0 Then HasAlpha = True: Exit Function
    Next
End Function

' The colors times alpha.
Private Sub Multiply()
    Dim i As LongLong, a As Long, k As Long
    Set mSoft = mColor.Copy()
    For i = mSoft.Memory To mSoft.Memory + mSoft.Room - 4 Step 4
        a = MemByte(i + 3)
        If a < 255 Then
            For k = 0 To 2: MemByte(i + k) = MemByte(i + k) * a \ 255: Next
        End If
    Next
End Sub

Friend Property Get Wide() As Long
    Wide = mColor.Wide
End Property

Friend Property Get High() As Long
    High = mColor.High
End Property

' The place that points when the icon is drawn Size pixels wide and high (0: its own size).
Friend Sub Spot(ByVal Size As Long, ByRef X As Long, ByRef Y As Long)
    X = mSpotX: Y = mSpotY
    If Size > 0 Then X = (2 * X * Size + mColor.Wide) \ (2 * mColor.Wide): Y = (2 * Y * Size + mColor.High) \ (2 * mColor.High)
End Sub

' ---------------------------------------------------------------- another size

Private Sub Resize(ByVal X As Long, ByVal Y As Long)
    Dim w As Long, h As Long
    w = mColor.Wide: h = mColor.High
    Set mMask = Joined(mMask, X, Y)
    If Not mDeep Or w > 2 * X + 1 Or h > 2 * Y + 1 Then
        Set mColor = Picked(X, Y)
    ElseIf w = 2 * X And h = 2 * Y Then
        Set mColor = Halved(X, Y)
    Else
        Set mColor = Smooth(X, Y)
    End If
End Sub

' As StretchBlt does it: a pixel that several become is set when all of them are.
Private Function Joined(ByVal M As GdiBitmap, ByVal X As Long, ByVal Y As Long) As GdiBitmap
    Dim s As GdiDc, d As GdiDc
    Set Joined = NewMap(X, Y, 1)
    Set s = New GdiDc
    s.UseBitmap M
    Set d = New GdiDc
    d.UseBitmap Joined
    d.Blit 0, 0, X, Y, s, 0, 0, M.Wide, M.High, 204, True
End Function

' Each pixel is the one in the middle of its place.
Private Function Picked(ByVal X As Long, ByVal Y As Long) As GdiBitmap
    Dim i As Long, j As Long, s As LongLong, d As LongLong
    Set Picked = NewMap(X, Y, 32)
    For j = 0 To Y - 1
        s = mColor.Row((2 * j + 1) * mColor.High \ (2 * Y)): d = Picked.Row(j)
        For i = 0 To X - 1
            MemLong(d + i * 4^) = MemLong(s + ((2 * i + 1) * mColor.Wide \ (2 * X)) * 4^)
        Next
    Next
End Function

' Each pixel is the average of four.
Private Function Halved(ByVal X As Long, ByVal Y As Long) As GdiBitmap
    Dim i As Long, j As Long, k As Long, s As LongLong, d As LongLong, n As LongLong
    Set Halved = NewMap(X, Y, 32)
    n = mColor.Stride
    For j = 0 To Y - 1
        For i = 0 To X - 1
            s = mColor.Row(j * 2) + i * 8^: d = Halved.Row(j) + i * 4^
            For k = 0 To 3
                MemByte(d + k) = (CLng(MemByte(s + k)) + MemByte(s + k + 4) + MemByte(s + n + k) + MemByte(s + n + k + 4)) \ 4
            Next
        Next
    Next
End Function

' The corners stay corners, what is between is mixed of the four pixels around.
Private Function Smooth(ByVal X As Long, ByVal Y As Long) As GdiBitmap
    Dim i As Long, j As Long, k As Long, x1 As Long, y1 As Long, a As Long, b As Long, s As LongLong, t As LongLong, d As LongLong, u As Long, v As Long
    Set Smooth = NewMap(X, Y, 32)
    For j = 0 To Y - 1
        Between j, Y, mColor.High, y1, b
        For i = 0 To X - 1
            Between i, X, mColor.Wide, x1, a
            s = mColor.Row(y1) + x1 * 4^
            t = s: If b > 0 Then t = s + mColor.Stride
            d = Smooth.Row(j) + i * 4^
            For k = 0 To 3
                u = MemByte(s + k) * 256&: v = MemByte(t + k) * 256&
                If a > 0 Then u = u + (CLng(MemByte(s + k + 4)) - MemByte(s + k)) * a: v = v + (CLng(MemByte(t + k + 4)) - MemByte(t + k)) * a
                MemByte(d + k) = (u * (256 - b) + v * b) \ 65536
            Next
        Next
    Next
End Function

' Place I of N in M pixels: the pixel and how many 256ths past it.
Private Sub Between(ByVal I As Long, ByVal N As Long, ByVal M As Long, ByRef First As Long, ByRef Part As Long)
    Dim v As LongLong
    If N > 1 Then v = I * 256^ * (M - 1) \ (N - 1)
    First = v \ 256
    Part = v And 255
End Sub

' ---------------------------------------------------------------- drawing

' Flags: 1 the mask, 2 the colors, 3 the icon. Under: a brush for the ground, or Nothing. (With one GDI looks at the flags only for alpha.)
Friend Sub Draw(ByVal D As GdiDc, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Under As GdiBrush, ByVal Flags As Long)
    Dim fore As Long, back As Long, way As Long, both As Boolean
    both = Flags = 3 Or Not Under Is Nothing
    If Not Under Is Nothing Then D.BrushBox X, Y, X + W, Y + H, Under, 13
    If Flags = 3 And Not mSoft Is Nothing Then
        Dim s As GdiDc
        Set s = New GdiDc
        s.UseBitmap mSoft
        D.Blend X, Y, W, H, s, 0, 0, mSoft.Wide, mSoft.High, 255, True
        Exit Sub
    End If
    fore = D.Fore: back = D.Back: way = D.Stretch
    D.Fore = 0: D.Back = &HFFFFFF: D.Stretch = IIf(mPlain, 1, 3)
    If both Or Flags = 1 Then Part D, X, Y, W, H, mMask, IIf(both, 136, 204)          ' SRCAND, SRCCOPY
    If both Or Flags = 2 Then Part D, X, Y, W, H, mColor, IIf(both, 102, 204)         ' SRCINVERT, SRCCOPY
    D.Fore = fore: D.Back = back: D.Stretch = way
End Sub

Private Sub Part(ByVal D As GdiDc, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal M As GdiBitmap, ByVal Rop As Long)
    Dim s As GdiDc
    Set s = New GdiDc
    s.UseBitmap M
    D.Blit X, Y, W, H, s, 0, 0, M.Wide, M.High, Rop
End Sub
