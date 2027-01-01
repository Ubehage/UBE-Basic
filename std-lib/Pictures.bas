Attribute VB_Name = "Pictures"
' Pictures read from files and written to them (vb6-lang/24-app-and-globals.md "Pictures"): the same code on both systems, so a
' file gives the same pixels everywhere. PNG is in PicPng.bas, JPEG in PicJpeg.bas. Only std-lib sees these names.
Option Explicit

' A picture as it comes out of a file.
Public Type MetaPlay
    Dc As LongLong
    Handle As LongLong
    X As Long                     ' the place that is asked for (sizes below 0 turn it round)
    Y As Long
    W As Long
    H As Long
    Left As Long                  ' where the whole metafile lies then
    Top As Long
    Wide As Long
    High As Long
End Type

Public Type Raster
    Wide As Long
    High As Long
    Bits As LongLong              ' the pixels, from the top left on: blue, green, red, alpha (MemAlloc)
    Clear As Boolean              ' some pixels are not wholly solid
    Depth As Long                 ' bits a pixel has in the file: 1, 4, 8 (with Index and Palette), 24, 32
    Index As LongLong             ' a byte for each pixel, its place in the palette (MemAlloc), or 0
    Palette(0 To 255) As Long     ' blue + 256 * green + 65536 * red
End Type

Public Const MAX_PIXELS As LongLong = 268435456

Public Sub RasterFree(R As Raster)
    If R.Bits <> 0 Then MemFree R.Bits: R.Bits = 0
    If R.Index <> 0 Then MemFree R.Index: R.Index = 0
End Sub

' Memory for the pixels. False when the size is none.
Public Function RasterMake(R As Raster, ByVal Wide As LongLong, ByVal High As LongLong, ByVal Indexed As Boolean) As Boolean
    If Wide < 1 Or High < 1 Or Wide > 65535 Or High > 65535 Then Exit Function
    If Wide * High > MAX_PIXELS Then Exit Function
    R.Wide = Wide: R.High = High
    R.Bits = MemAlloc(Wide * High * 4)
    If Indexed Then R.Index = MemAlloc(Wide * High)
    RasterMake = True
End Function

' The pixels of an indexed picture get their colors; the color number See (-1: none) is clear.
Public Sub RasterColors(R As Raster, ByVal See As Long)
    Dim i As LongLong, c As Long, n As LongLong
    n = R.Wide * CLngLng(R.High)
    For i = 0 To n - 1
        c = MemByte(R.Index + i)
        If c = See Then
            MemLong(R.Bits + i * 4) = R.Palette(c) And &HFFFFFF
            R.Clear = True
        Else
            MemLong(R.Bits + i * 4) = R.Palette(c) Or &HFF000000
        End If
    Next
End Sub

' What the N bytes at P are: 1 a bitmap file, 2 GIF, 3 PNG, 4 JPEG, 5 an icon, 6 a cursor, 7 a metafile with a size, 8 an enhanced one;
' 0 none of these.
Public Function PictureKind(ByVal P As LongLong, ByVal N As LongLong) As Long
    Dim a As Long
    If N < 16 Then Exit Function
    a = MemLong(P)
    If (a And 65535) = &H4D42& Then
        PictureKind = 1
    ElseIf a = &H38464947 Then
        PictureKind = 2
    ElseIf a = &H474E5089 Then
        PictureKind = 3
    ElseIf (a And &HFFFFFF) = &HFFD8FF Then
        PictureKind = 4
    ElseIf a = &H10000 Then
        PictureKind = 5
    ElseIf a = &H20000 Then
        PictureKind = 6
    ElseIf a = &H9AC6CDD7 Then
        PictureKind = 7
    ElseIf a = 1 And N >= 88 Then
        If MemLong(P + 40) = &H464D4520 Then PictureKind = 8
    End If
End Function

' Reads the bitmap file, GIF, PNG or JPEG at P. False when it is not a good one.
Public Function Decode(ByVal P As LongLong, ByVal N As LongLong, R As Raster) As Boolean
    Select Case PictureKind(P, N)
    Case 1: Decode = DecodeBmp(P, N, R)
    Case 2: Decode = DecodeGif(P, N, R)
    Case 3: Decode = PicPng.DecodePng(P, N, R)
    Case 4: Decode = PicJpeg.DecodeJpeg(P, N, R)
    End Select
    If Not Decode Then RasterFree R
End Function

' ---------------------------------------------------------------- bitmap files

' A color of a part of 16 or 32 bits: the bits of Mask, as 0 to 255.
Private Function Part(ByVal V As LongLong, ByVal Mask As LongLong) As Long
    Dim top As LongLong, low As LongLong, x As LongLong
    If Mask = 0 Then Exit Function
    low = Mask And -Mask
    top = Mask \ low
    x = (V And Mask) \ low
    If top = 255 Then
        Part = x
    ElseIf top = 31 Then
        Part = x * 8 + x \ 4
    ElseIf top = 63 Then
        Part = x * 4 + x \ 16
    Else
        Part = (x * 255) \ top
    End If
End Function

Private Function DecodeBmp(ByVal P As LongLong, ByVal N As LongLong, R As Raster) As Boolean
    Dim h As LongLong, size As LongLong, w As LongLong, high As LongLong, bits As Long, how As Long, used As LongLong, pal As LongLong, off As LongLong
    Dim x As LongLong, y As LongLong, i As LongLong, stride As LongLong, up As Boolean, s As LongLong, d As LongLong, c As LongLong
    Dim mr As LongLong, mg As LongLong, mb As LongLong, entry As Long
    If N < 26 Then Exit Function
    off = MemLong(P + 10) And &HFFFFFFFF^
    h = P + 14
    size = MemLong(h) And &HFFFFFFFF^
    entry = 4
    If size = 12 Then
        w = MemInteger(h + 4) And 65535: high = MemInteger(h + 6) And 65535
        bits = MemInteger(h + 10): entry = 3
    ElseIf size >= 40 And 14 + size <= N Then
        w = MemLong(h + 4): high = MemLong(h + 8)
        bits = MemInteger(h + 14): how = MemLong(h + 16): used = MemLong(h + 32) And &HFFFFFFFF^
    Else
        Exit Function
    End If
    up = high > 0
    high = Abs(high)
    Select Case bits
    Case 1, 4, 8, 16, 24, 32
    Case Else: Exit Function
    End Select
    pal = h + size
    mr = &H7C00: mg = &H3E0: mb = &H1F
    If bits = 32 Then mr = &HFF0000: mg = 65280: mb = 255
    If how = 3 Or how = 6 Then
        If bits <> 16 And bits <> 32 Or 14 + size + 12 > N Then Exit Function
        If size = 40 Then i = pal Else i = h + 40
        mr = MemLong(i) And &HFFFFFFFF^: mg = MemLong(i + 4) And &HFFFFFFFF^: mb = MemLong(i + 8) And &HFFFFFFFF^
    ElseIf how <> 0 And Not (how = 1 And bits = 8) And Not (how = 2 And bits = 4) Then
        Exit Function
    End If
    If off < 14 + size Or off >= N Then Exit Function
    If Not RasterMake(R, w, high, bits <= 8) Then Exit Function
    R.Depth = IIf(bits <= 8, bits, 24)
    If bits <= 8 Then
        If used < 1 Or used > 2 ^ bits Then used = 2 ^ bits
        If pal + used * entry > P + off Then used = (P + off - pal) \ entry
        For i = 0 To used - 1
            c = pal + i * entry
            R.Palette(i) = MemByte(c) + MemByte(c + 1) * 256& + MemByte(c + 2) * 65536
        Next
    End If
    If how = 1 Or how = 2 Then
        ReadRuns R, P + off, P + N, bits, up
        RasterColors R, -1
        DecodeBmp = True
        Exit Function
    End If
    stride = ((w * bits + 31) \ 32) * 4
    If off + stride * high > N Then Exit Function
    For y = 0 To high - 1
        s = P + off + stride * IIf(up, high - 1 - y, y)
        If bits <= 8 Then
            d = R.Index + y * w
            Select Case bits
            Case 8
                MemCopy d, s, w
            Case 4
                For x = 0 To w - 1
                    c = MemByte(s + x \ 2)
                    If (x And 1) = 0 Then MemByte(d + x) = c \ 16 Else MemByte(d + x) = c And 15
                Next
            Case 1
                For x = 0 To w - 1
                    If (MemByte(s + x \ 8) And ShiftLeft(1^, 7 - (x And 7))) <> 0 Then MemByte(d + x) = 1
                Next
            End Select
        Else
            d = R.Bits + y * w * 4
            Select Case bits
            Case 24
                For x = 0 To w - 1
                    MemLong(d + x * 4) = MemByte(s) + MemByte(s + 1) * 256& + MemByte(s + 2) * 65536 Or &HFF000000
                    s = s + 3
                Next
            Case Else
                For x = 0 To w - 1
                    If bits = 16 Then c = MemInteger(s + x * 2) And 65535 Else c = MemLong(s + x * 4) And &HFFFFFFFF^
                    MemLong(d + x * 4) = Part(c, mb) + Part(c, mg) * 256 + Part(c, mr) * 65536 Or &HFF000000
                Next
            End Select
        End If
    Next
    If bits <= 8 Then RasterColors R, -1
    DecodeBmp = True
End Function

' The runs of a compressed bitmap file, from S up to Ends.
Private Sub ReadRuns(R As Raster, ByVal S As LongLong, ByVal Ends As LongLong, ByVal Bits As Long, ByVal Up As Boolean)
    Dim x As LongLong, y As LongLong, a As Long, b As Long, i As Long, c As Long
    Do While S + 1 < Ends And y < R.High
        a = MemByte(S): b = MemByte(S + 1)
        S = S + 2
        If a > 0 Then
            For i = 0 To a - 1
                If Bits = 8 Then
                    c = b
                ElseIf (i And 1) = 0 Then
                    c = b \ 16
                Else
                    c = b And 15
                End If
                PutIndex R, x, y, c, Up
                x = x + 1
            Next
        ElseIf b = 0 Then
            x = 0: y = y + 1
        ElseIf b = 1 Then
            Exit Do
        ElseIf b = 2 Then
            If S + 1 >= Ends Then Exit Do
            x = x + MemByte(S): y = y + MemByte(S + 1)
            S = S + 2
        Else
            For i = 0 To b - 1
                If Bits = 8 Then a = i Else a = i \ 2
                If S + a >= Ends Then Exit For
                c = MemByte(S + a)
                If Bits = 4 Then If (i And 1) = 0 Then c = c \ 16 Else c = c And 15
                PutIndex R, x, y, c, Up
                x = x + 1
            Next
            If Bits = 8 Then a = b Else a = (b + 1) \ 2
            S = S + a + (a And 1)
        End If
    Loop
End Sub

Private Sub PutIndex(R As Raster, ByVal X As LongLong, ByVal Y As LongLong, ByVal C As Long, ByVal Up As Boolean)
    If X >= R.Wide Or Y >= R.High Then Exit Sub
    If Up Then Y = R.High - 1 - Y
    MemByte(R.Index + Y * R.Wide + X) = C
End Sub

' ---------------------------------------------------------------- GIF

' The first picture of the file, on its whole area.
Private Function DecodeGif(ByVal P As LongLong, ByVal N As LongLong, R As Raster) As Boolean
    Dim at As LongLong, f As Long, w As Long, h As Long, see As Long, i As Long, k As Long, x0 As Long, y0 As Long, iw As Long, ih As Long
    Dim data As LongLong, size As LongLong
    If N < 14 Then Exit Function
    w = MemInteger(P + 6) And 65535: h = MemInteger(P + 8) And 65535
    f = MemByte(P + 10)
    see = -1
    at = 13
    If (f And 128) <> 0 Then
        k = 2 ^ ((f And 7) + 1)
        If at + k * 3 > N Then Exit Function
        ReadGifColors R, P + at, k
        at = at + k * 3
    End If
    Do
        If at >= N Then Exit Function
        Select Case MemByte(P + at)
        Case 33                                           ' an extension
            If at + 7 < N Then
                If MemByte(P + at + 1) = 249 And (MemByte(P + at + 3) And 1) <> 0 Then see = MemByte(P + at + 6)
            End If
            at = at + 2
            Do
                If at >= N Then Exit Function
                k = MemByte(P + at)
                at = at + 1 + k
            Loop While k <> 0
        Case 44                                           ' the picture
            If at + 11 > N Then Exit Function
            x0 = MemInteger(P + at + 1) And 65535: y0 = MemInteger(P + at + 3) And 65535
            iw = MemInteger(P + at + 5) And 65535: ih = MemInteger(P + at + 7) And 65535
            f = MemByte(P + at + 9)
            at = at + 10
            If (f And 128) <> 0 Then
                k = 2 ^ ((f And 7) + 1)
                If at + k * 3 > N Then Exit Function
                ReadGifColors R, P + at, k
                at = at + k * 3
            End If
            Exit Do
        Case Else
            Exit Function
        End Select
    Loop
    If w = 0 Or h = 0 Then w = x0 + iw: h = y0 + ih
    If Not RasterMake(R, w, h, True) Then Exit Function
    R.Depth = 8
    ' what the picture does not cover is clear when a color is, else the first color
    If see > 0 Then
        For size = 0 To w * CLngLng(h) - 1: MemByte(R.Index + size) = see: Next
    End If
    DecodeGif = GifPixels(R, P, at, N, x0, y0, iw, ih, (f And 64) <> 0)
    RasterColors R, see
End Function

Private Sub ReadGifColors(R As Raster, ByVal S As LongLong, ByVal Count As Long)
    Dim i As Long
    For i = 0 To Count - 1
        R.Palette(i) = MemByte(S + i * 3 + 2) + MemByte(S + i * 3 + 1) * 256& + MemByte(S + i * 3) * 65536
    Next
End Sub

' The codes from At on: each stands for a row of pixels.
Private Function GifPixels(R As Raster, ByVal P As LongLong, ByVal At As LongLong, ByVal N As LongLong, _
    ByVal X0 As Long, ByVal Y0 As Long, ByVal Wide As Long, ByVal High As Long, ByVal Laced As Boolean) As Boolean
    Dim before(0 To 4095) As Integer, last(0 To 4095) As Byte, pile(0 To 4096) As Byte
    Dim first As Long, bits As Long, size As Long, clr As Long, nxt As Long, code As Long, prev As Long, c As Long, k As Long, head As Long
    Dim hold As LongLong, have As Long, rest As Long, x As Long, y As Long, pass As Long, stepY As Long
    If At >= N Or Wide = 0 Or High = 0 Then Exit Function
    first = MemByte(P + At)
    If first < 1 Or first > 11 Then Exit Function
    At = At + 1
    clr = 2 ^ first: size = first + 1: nxt = clr + 2: prev = -1
    For k = 0 To clr - 1: last(k) = k: Next
    stepY = IIf(Laced, 8, 1)
    Do
        Do While have < size
            If rest = 0 Then
                If At >= N Then GifPixels = (y > 0): Exit Function
                rest = MemByte(P + At): At = At + 1
                If rest = 0 Then GifPixels = (y > 0 Or x > 0): Exit Function
            End If
            If At >= N Then GifPixels = (y > 0): Exit Function
            hold = hold + ShiftLeft(MemByte(P + At), have)
            At = At + 1: rest = rest - 1: have = have + 8
        Loop
        code = hold And (ShiftLeft(1^, size) - 1)
        hold = ShiftRight(hold, size): have = have - size
        If code = clr Then
            size = first + 1: nxt = clr + 2: prev = -1
        ElseIf code = clr + 1 Then
            GifPixels = True
            Exit Function
        Else
            If prev < 0 Then
                If code >= clr Then Exit Function
                c = code
            ElseIf code < nxt Then
                c = code
            ElseIf code = nxt Then
                pile(0) = head: k = 1: c = prev           ' the row before, and its first pixel once more
            Else
                Exit Function
            End If
            If prev < 0 Or code < nxt Then k = 0
            Do While c >= clr
                pile(k) = last(c): k = k + 1
                c = before(c)
            Loop
            head = last(c)
            pile(k) = head
            If prev >= 0 And nxt < 4096 Then
                before(nxt) = prev: last(nxt) = head
                nxt = nxt + 1
                If nxt = ShiftLeft(1^, size) And size < 12 Then size = size + 1
            End If
            prev = code
            For k = k To 0 Step -1
                If X0 + x < R.Wide And Y0 + y < R.High Then MemByte(R.Index + (Y0 + y) * CLngLng(R.Wide) + X0 + x) = pile(k)
                x = x + 1
                If x = Wide Then
                    x = 0
                    y = y + stepY
                    Do While y >= High
                        If Not Laced Or pass = 3 Then GifPixels = True: Exit Function
                        pass = pass + 1
                        y = 8 \ 2 ^ pass
                        stepY = 16 \ 2 ^ pass
                    Loop
                End If
            Next
        End If
    Loop
End Function

' ---------------------------------------------------------------- a bitmap file to write

' R as the bytes of a bitmap file, in the depth it had.
Public Sub EncodeBmp(R As Raster, Bytes() As Byte)
    Dim bits As Long, colors As Long, stride As LongLong, off As LongLong, size As LongLong, x As LongLong, y As LongLong, s As LongLong, d As LongLong, p As LongLong, i As Long, c As Long
    bits = R.Depth
    If R.Index = 0 Then bits = IIf(R.Clear, 32, 24) Else colors = 2 ^ bits
    stride = ((R.Wide * CLngLng(bits) + 31) \ 32) * 4
    off = 54 + colors * 4
    size = off + stride * R.High
    ReDim Bytes(0 To size - 1)
    p = VarPtr(Bytes(0))
    MemInteger(p) = &H4D42
    MemLong(p + 2) = size: MemLong(p + 10) = off
    MemLong(p + 14) = 40: MemLong(p + 18) = R.Wide: MemLong(p + 22) = R.High
    MemInteger(p + 26) = 1: MemInteger(p + 28) = bits
    MemLong(p + 34) = stride * R.High
    For i = 0 To colors - 1: MemLong(p + 54 + i * 4) = R.Palette(i): Next
    For y = 0 To R.High - 1
        d = p + off + stride * (R.High - 1 - y)
        If colors > 0 Then
            s = R.Index + y * R.Wide
            If bits = 8 Then
                MemCopy d, s, R.Wide
            Else
                For x = 0 To R.Wide - 1
                    c = MemByte(s + x)
                    If bits = 4 Then
                        If (x And 1) = 0 Then c = c * 16
                        MemByte(d + x \ 2) = MemByte(d + x \ 2) Or c
                    ElseIf c <> 0 Then
                        MemByte(d + x \ 8) = MemByte(d + x \ 8) Or ShiftLeft(1^, 7 - (x And 7))
                    End If
                Next
            End If
        Else
            s = R.Bits + y * R.Wide * 4
            If bits = 32 Then
                MemCopy d, s, R.Wide * 4^
            Else
                For x = 0 To R.Wide - 1
                    MemInteger(d) = MemInteger(s): MemByte(d + 2) = MemByte(s + 2)
                    d = d + 3: s = s + 4
                Next
            End If
        End If
    Next
End Sub

' ---------------------------------------------------------------- files

' The whole file. Error 53 with its name when it is not there.
Public Sub ReadWhole(ByVal FileName As String, Bytes() As Byte)
    Dim f As Integer, n As LongLong
    If Dir$(FileName, vbHidden Or vbSystem Or vbReadOnly) = "" Then Err.Raise 53, , "File not found: '" & FileName & "'"
    If ProjectHomes Then
        f = FilesOpenNext(FileName, 32, 1)
    Else
        f = FreeFile
        Open FileName For Binary Access Read As #f
    End If
    n = LOF(f)
    If n > 0 Then
        ReDim Bytes(0 To n - 1)
        Get #f, , Bytes
    Else
        ReDim Bytes(0 To 0)
    End If
    Close #f
End Sub

Public Sub WriteWhole(ByVal FileName As String, Bytes() As Byte)
    Dim f As Integer
    If ProjectHomes Then
        f = FilesOpenNext(FileName, 2, 0)                 ' (it starts empty)
        Close #f
        f = FilesOpenNext(FileName, 32, 2)
    Else
        f = FreeFile
        Open FileName For Output As #f
        Close #f
        Open FileName For Binary Access Write As #f
    End If
    Put #f, , Bytes
    Close #f
End Sub

' LoadPicture and what a .frx holds: the N bytes at P. Size, X, Y: which picture of an icon file.
Public Function PictureOf(ByVal P As LongLong, ByVal N As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Depth As Long) As StdPicture
    Dim pic As StdPicture
    Set pic = New StdPicture
    If N > 0 Then
        If Not pic.Take(P, N, X, Y, Depth) Then FormError 481
    Else
        pic.TakeNone
    End If
    Set PictureOf = pic
End Function

' A picture in a .frx (compiler/FormFile.cls): At has its length, and then its bytes.
Public Function PictureData(ByVal At As LongLong) As StdPicture
    Set PictureData = PictureOf(At + 8, MemLongLong(At), 0, 0, 0)
End Function

' A text in a .frx: At has its length, and then its characters (LettersOf).
Public Function TextData(ByVal At As LongLong) As String
    Dim b() As Byte, n As LongLong
    n = MemLongLong(At)
    If n = 0 Then Exit Function
    ReDim b(0 To n - 1)
    MemCopy VarPtr(b(0)), At + 8, n
    TextData = LettersOf(b)
End Function

' The text of a form's file: in the code page of the PC, as VB6 writes it, or in UTF-8, as the IDE writes letters that the code page does not have.
' A text that can be read as UTF-8 is UTF-8, as in the source files themselves.
Public Function LettersOf(ByRef Bytes() As Byte) As String
    Dim i As Long, n As Long, k As Long, c As Long, u As Long, most As Long, isWide As Boolean
    most = UBound(Bytes) + 1
    If most = 0 Then Exit Function
    LettersOf = Space$(most)
    Do While i < most
        c = Bytes(i)
        i = i + 1
        Select Case c
        Case Is < &H80: k = 0
        Case &HC2 To &HDF: k = 1: c = c And 31
        Case &HE0 To &HEF: k = 2: c = c And 15
        Case &HF0 To &HF4: k = 3: c = c And 7
        Case Else: GoTo Plain
        End Select
        If k > 0 Then isWide = True
        If i + k > most Then GoTo Plain
        For k = k To 1 Step -1
            u = Bytes(i)
            If (u And &HC0) <> &H80 Then GoTo Plain
            c = c * 64 + (u And 63)
            i = i + 1
        Next
        If c >= &H10000 Then
            If c > &H10FFFF Then GoTo Plain
            c = c - &H10000
            n = n + 1
            Mid$(LettersOf, n, 1) = ChrW$(&HD800& + c \ 1024)
            c = &HDC00& + (c And 1023)
        End If
        n = n + 1
        Mid$(LettersOf, n, 1) = ChrW$(c)
    Loop
    If isWide Then LettersOf = Left$(LettersOf, n): Exit Function
Plain:
    LettersOf = StrConv(Bytes, vbUnicode)
End Function

' The same bytes.
Public Function DataBytes(ByVal At As LongLong) As Variant
    Dim b() As Byte, n As LongLong
    n = MemLongLong(At)
    b = ""
    If n > 0 Then ReDim b(0 To n - 1): MemCopy VarPtr(b(0)), At + 8, n
    DataBytes = b
End Function

' The picture that a field of a database holds: the bytes of a picture file; and those of a picture.
Public Function PictureOfField(ByVal Value As Variant) As StdPicture
    Dim b() As Byte
    If VarType(Value) = vbArray + vbByte Then
        b = Value
        On Error GoTo None
        If UBound(b) >= 0 Then Set PictureOfField = PictureOf(VarPtr(b(0)), UBound(b) + 1, 0, 0, 0): Exit Function
    End If
None:
    Set PictureOfField = NoPicture()
End Function

Public Function FieldOfPicture(ByVal Shown As StdPicture) As Variant
    Dim b() As Byte
    If Shown.IsEmpty Then FieldOfPicture = Null: Exit Function
    Shown.FileBytes b
    FieldOfPicture = b
End Function

' Plays a metafile (Kind 2: an old one, 4: an enhanced one); At: a MetaPlay. StdPicture.Draw calls it through Runtime.MetaPlayer.
Public Function PlayMeta(ByVal Block As LongLong, ByVal Kind As LongLong, ByVal At As LongLong) As Long
    Dim m As MetaPlay, r(0 To 3) As Long
    MemCopy VarPtr(m), At, LenB(m)
    Win32.SaveDC m.Dc
    Win32.IntersectClipRect m.Dc, IIf(m.W < 0, m.X + m.W + 1, m.X), IIf(m.H < 0, m.Y + m.H + 1, m.Y), IIf(m.W < 0, m.X + 1, m.X + m.W), _
        IIf(m.H < 0, m.Y + 1, m.Y + m.H)
    r(0) = m.Left: r(1) = m.Top
    If Kind = 2 Then
        Win32.LPtoDP m.Dc, VarPtr(r(0)), 1
        Win32.SetMapMode m.Dc, 8                                ' MM_ANISOTROPIC
        Win32.SetViewportOrgEx m.Dc, r(0), r(1), 0
        Win32.SetViewportExtEx m.Dc, m.Wide, m.High, 0
        Win32.PlayMetaFile m.Dc, m.Handle
    Else
        r(2) = r(0) + m.Wide: r(3) = r(1) + m.High
        Win32.PlayEnhMetaFile m.Dc, m.Handle, VarPtr(r(0))
    End If
    Win32.RestoreDC m.Dc, -1
End Function

Public Function NoPicture() As StdPicture
    ' (not by PictureOf: that would bring the readers of all kinds of pictures into every program with a button)
    Set NoPicture = New StdPicture
    NoPicture.TakeNone
End Function
