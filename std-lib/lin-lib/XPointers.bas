Attribute VB_Name = "XPointers"
' Pointers in colour, with soft edges and of any size. libX11 knows only those of two colours; the server's extension RENDER makes the others, and is
' asked over a connection of its own (XWire). What that makes is there for the forms' connection too, as long as this one is open.
Option Explicit

Private Const STRIP As Long = 60000                 ' a request has at most 65535 Longs
Private PerThread mWire As XWire
Private PerThread mRender As Long                   ' the extension's number
Private PerThread mFormat As Long                   ' the server's name for pixels of 32 bits with opacity
Private PerThread mTried As Boolean
Private PerThread L() As Long

' X's cursor of Wide times High dots, from the top left one on: opacity, red, green, blue. 0: the server cannot do that.
Public Function DotsPointer(Dots() As Long, ByVal Wide As Long, ByVal High As Long, ByVal SpotX As Long, ByVal SpotY As Long) As LongLong
    Dim map As Long, gc As Long, pic As Long, made As Long, x As Long, y As Long, rows As Long, n As Long, k As Long, c As Long, a As Long, last As Long
    If Not Connected() Then Exit Function
    If Wide < 1 Or High < 1 Or Wide > 4096 Or High > 4096 Then Exit Function
    map = mWire.NewId(): gc = mWire.NewId(): pic = mWire.NewId(): made = mWire.NewId()
    L(1) = map: L(2) = mWire.Root: L(3) = Wide + High * 65536
    mWire.Request 53, 32, L, 4                      ' CreatePixmap
    L(1) = gc: L(2) = map: L(3) = 0
    mWire.Request 55, 0, L, 4                       ' CreateGC
    Do While y < High
        rows = STRIP \ Wide
        If rows > High - y Then rows = High - y
        n = 6
        If UBound(L) < n + rows * Wide Then ReDim L(0 To n + rows * Wide)
        L(1) = map: L(2) = gc: L(3) = Wide + rows * 65536: L(4) = y * 65536: L(5) = 32 * 256
        For k = y * Wide To (y + rows) * Wide - 1
            c = Dots(k)
            a = ((c And &HFF000000) \ &H1000000) And 255
            ' (the colours times the opacity)
            If a = 0 Then
                L(n) = 0
            ElseIf a = 255 Then
                L(n) = c
            Else
                L(n) = (c And &HFF000000) Or ((((c And &HFF0000) \ 65536) * a + 127) \ 255) * 65536 Or ((((c And &HFF00&) \ 256) * a + 127) \ 255) * 256 Or ((c And 255) * a + 127) \ 255
            End If
            n = n + 1
        Next
        mWire.Request 72, 2, L, n                   ' PutImage, ZPixmap
        y = y + rows
    Loop
    L(1) = pic: L(2) = map: L(3) = mFormat: L(4) = 0
    mWire.Request mRender, 4, L, 5                  ' CreatePicture
    L(1) = made: L(2) = pic: L(3) = SpotX + SpotY * 65536
    last = mWire.Request(mRender, 27, L, 4)         ' CreateCursor
    ' (when anything before failed, this did too)
    If Not mWire.HasFailed(last) And Not mWire.IsOver Then DotsPointer = made
    L(1) = pic: mWire.Request mRender, 7, L, 2      ' FreePicture
    L(1) = gc: mWire.Request 60, 0, L, 2
    L(1) = map: mWire.Request 54, 0, L, 2
    ' (events that all programs get, of another keyboard)
    Do While mWire.NextEvent() <> 0: Loop
End Function

Private Function Connected() As Boolean
    Dim w As XWire, r As LongLong, p As LongLong, i As Long
    If mTried Then
        If Not mWire Is Nothing Then Connected = Not mWire.IsOver
        Exit Function
    End If
    mTried = True
    Set w = New XWire
    If Not w.Dial() Then Exit Function
    XServer.EndsWithDots w.Fd
    If w.HighFirst Then Exit Function
    ReDim L(0 To 1023)
    L(1) = 6: L(2) = &H444E4552: L(3) = &H5245      ' "RENDER"
    w.Request 98, 0, L, 4                           ' QueryExtension
    r = w.Answer()
    If r = 0 Then Exit Function
    If MemByte(r + 8) <> 0 Then mRender = MemByte(r + 9)
    MemFree r
    If mRender = 0 Then Exit Function
    L(1) = 0: L(2) = 11
    w.Request mRender, 0, L, 3                      ' QueryVersion: cursors came with 0.5
    r = w.Answer()
    If r = 0 Then Exit Function
    i = MemLong(r + 8) * 1000 + MemLong(r + 12)
    MemFree r
    If i < 5 Then Exit Function
    w.Request mRender, 1, L, 1                      ' QueryPictFormats
    r = w.Answer()
    If r = 0 Then Exit Function
    p = r + 32
    For i = 1 To MemLong(r + 8)
        ' direct colour, 32 bits; red at 16, green at 8, blue at 0, opacity at 24, 8 bits each
        If MemInteger(p + 4) = &H2001 And MemLong(p + 8) = &HFF0010 And MemLong(p + 12) = &HFF0008 And MemLong(p + 16) = &HFF0000 And MemLong(p + 20) = &HFF0018 Then mFormat = MemLong(p): Exit For
        p = p + 28
    Next
    MemFree r
    If mFormat = 0 Then Exit Function
    Set mWire = w
    Connected = True
End Function
