Attribute VB_Name = "PicPng"
' PNG files: every kind of color and depth, clear pixels, interlaced ones (for Pictures.bas). The data is unpacked as RFC 1950 and 1951 say.
' And the writing of them, for the clipboard and drag and drop.
Option Explicit

Private Type Codes                ' a table of codes: Look has for the next 10 bits length + 16 * value, longer ones are searched
    Look(0 To 1023) As Long
    Count(0 To 15) As Long
    Sorted(0 To 319) As Long
End Type

Private Type Packed
    At As LongLong
    Ends As LongLong
    Hold As LongLong
    Have As Long
    Out As LongLong
    OutAt As LongLong
    OutSize As LongLong
End Type

' At least Count bits (up to 32) are in Hold; zeros after the end.
Private Sub Fill(Z As Packed, ByVal Count As Long)
    Do While Z.Have < Count
        If Z.At < Z.Ends Then Z.Hold = Z.Hold Or ShiftLeft(MemByte(Z.At), Z.Have)
        Z.At = Z.At + 1
        Z.Have = Z.Have + 8
    Loop
End Sub

Private Function Bits(Z As Packed, ByVal Count As Long) As Long
    If Count = 0 Then Exit Function
    Fill Z, Count
    Bits = Z.Hold And (ShiftLeft(1^, Count) - 1)
    Z.Hold = ShiftRight(Z.Hold, Count)
    Z.Have = Z.Have - Count
End Function

' The table for the Count lengths at Lengths.
Private Sub MakeCodes(T As Codes, Lengths() As Byte, ByVal First As Long, ByVal Count As Long)
    Dim i As Long, k As Long, n As Long, code As Long, start(0 To 16) As Long, nxt(0 To 16) As Long, r As Long, b As Long
    For i = 0 To 1023: T.Look(i) = 0: Next
    For i = 0 To 15: T.Count(i) = 0: Next
    For i = 0 To Count - 1
        T.Count(Lengths(First + i)) = T.Count(Lengths(First + i)) + 1
    Next
    T.Count(0) = 0
    For i = 1 To 15
        code = (code + T.Count(i - 1)) * 2
        nxt(i) = code
        start(i + 1) = start(i) + T.Count(i)
    Next
    For i = 0 To Count - 1
        n = Lengths(First + i)
        If n > 0 Then
            T.Sorted(start(n)) = i: start(n) = start(n) + 1
            code = nxt(n): nxt(n) = code + 1
            If n <= 10 Then
                r = 0                                     ' the bits come the other way round
                For b = 1 To n: r = r * 2 + (code And 1): code = code \ 2: Next
                For k = r To 1023 Step 2 ^ n: T.Look(k) = n + 16 * i: Next
            End If
        End If
    Next
End Sub

' The next code, or -1.
Private Function NextCode(Z As Packed, T As Codes) As Long
    Dim v As Long, n As Long, code As Long, first As Long, at As Long
    Fill Z, 15
    v = T.Look(Z.Hold And 1023)
    If v <> 0 Then
        n = v And 15
        Z.Hold = ShiftRight(Z.Hold, n): Z.Have = Z.Have - n
        NextCode = v \ 16
        Exit Function
    End If
    For n = 1 To 15
        code = code * 2 + (Z.Hold And 1)
        Z.Hold = Z.Hold \ 2: Z.Have = Z.Have - 1
        If code - first < T.Count(n) Then NextCode = T.Sorted(at + code - first): Exit Function
        at = at + T.Count(n)
        first = (first + T.Count(n)) * 2
    Next
    NextCode = -1
End Function

' Unpacks what Z describes; False when it is no good.
Private Function Unpack(Z As Packed) As Boolean
    Dim last As Long, kind As Long, n As Long, lit As Codes, dist As Codes, lens(0 To 319) As Byte, i As Long, k As Long, c As Long, v As Long, hl As Long, hd As Long, hc As Long
    Dim d As LongLong
    c = Bits(Z, 16)
    If (c And 15) <> 8 Then Exit Function
    Do
        last = Bits(Z, 1): kind = Bits(Z, 2)
        Select Case kind
        Case 0
            c = Bits(Z, Z.Have And 7)
            n = Bits(Z, 16): c = Bits(Z, 16)
            Z.At = Z.At - Z.Have \ 8: Z.Have = 0: Z.Hold = 0
            If Z.At + n > Z.Ends Then n = Z.Ends - Z.At
            If n < 0 Then Exit Function
            If Z.OutAt + n > Z.OutSize Then n = Z.OutSize - Z.OutAt
            MemCopy Z.Out + Z.OutAt, Z.At, n
            Z.At = Z.At + n: Z.OutAt = Z.OutAt + n
        Case 1, 2
            If kind = 1 Then
                For i = 0 To 143: lens(i) = 8: Next
                For i = 144 To 255: lens(i) = 9: Next
                For i = 256 To 279: lens(i) = 7: Next
                For i = 280 To 287: lens(i) = 8: Next
                MakeCodes lit, lens, 0, 288
                For i = 0 To 29: lens(i) = 5: Next
                MakeCodes dist, lens, 0, 30
            Else
                hl = Bits(Z, 5) + 257: hd = Bits(Z, 5) + 1: hc = Bits(Z, 4) + 4
                If hl > 286 Or hd > 30 Then Exit Function
                For i = 0 To 18: lens(i) = 0: Next
                For i = 0 To hc - 1
                    lens(Choose(i + 1, 16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)) = Bits(Z, 3)
                Next
                MakeCodes lit, lens, 0, 19
                i = 0: v = 0
                Do While i < hl + hd
                    c = NextCode(Z, lit)
                    Select Case c
                    Case 0 To 15: v = c: n = 1
                    Case 16
                        If i = 0 Then Exit Function
                        n = 3 + Bits(Z, 2)
                    Case 17: v = 0: n = 3 + Bits(Z, 3)
                    Case 18: v = 0: n = 11 + Bits(Z, 7)
                    Case Else: Exit Function
                    End Select
                    If i + n > hl + hd Then Exit Function
                    For k = 1 To n: lens(i) = v: i = i + 1: Next
                Loop
                MakeCodes dist, lens, hl, hd
                MakeCodes lit, lens, 0, hl
            End If
            Do
                c = NextCode(Z, lit)
                If c < 0 Or c > 285 Or Z.At > Z.Ends + 8 Then Exit Function
                If c < 256 Then
                    If Z.OutAt < Z.OutSize Then MemByte(Z.Out + Z.OutAt) = c: Z.OutAt = Z.OutAt + 1
                ElseIf c = 256 Then
                    Exit Do
                Else
                    If c < 265 Then
                        n = c - 254
                    ElseIf c = 285 Then
                        n = 258
                    Else
                        k = (c - 261) \ 4
                        n = (4 + ((c - 265) And 3)) * 2 ^ k + 3 + Bits(Z, k)
                    End If
                    c = NextCode(Z, dist)
                    If c < 0 Or c > 29 Then Exit Function
                    If c < 4 Then
                        d = c + 1
                    Else
                        k = c \ 2 - 1
                        d = (2 + (c And 1)) * 2 ^ k + 1 + Bits(Z, k)
                    End If
                    If d > Z.OutAt Then Exit Function
                    If Z.OutAt + n > Z.OutSize Then n = Z.OutSize - Z.OutAt
                    For k = 1 To n
                        MemByte(Z.Out + Z.OutAt) = MemByte(Z.Out + Z.OutAt - d)
                        Z.OutAt = Z.OutAt + 1
                    Next
                End If
            Loop
        Case Else
            Exit Function
        End Select
    Loop Until last = 1
    Unpack = True
End Function

' Four bytes, the highest first.
Private Function Big(ByVal P As LongLong) As LongLong
    Big = MemByte(P) * 16777216^ + MemByte(P + 1) * 65536 + MemByte(P + 2) * 256& + MemByte(P + 3)
End Function

' A row of N bytes as its filter had it before; Prior: the row above (0: none), Gap: how far back the same part of the last pixel is.
Private Sub Unfilter(ByVal Row As LongLong, ByVal Prior As LongLong, ByVal N As LongLong, ByVal Gap As Long, ByVal How As Long)
    Dim i As LongLong, a As Long, b As Long, c As Long, x As Long, pa As Long, pb As Long, pc As Long
    For i = 0 To N - 1
        a = 0: b = 0: c = 0
        If i >= Gap Then a = MemByte(Row + i - Gap)
        If Prior <> 0 Then
            b = MemByte(Prior + i)
            If i >= Gap Then c = MemByte(Prior + i - Gap)
        End If
        Select Case How
        Case 1: x = a
        Case 2: x = b
        Case 3: x = (a + b) \ 2
        Case 4
            pa = Abs(b - c): pb = Abs(a - c): pc = Abs(a + b - 2 * c)
            If pa <= pb And pa <= pc Then
                x = a
            ElseIf pb <= pc Then
                x = b
            Else
                x = c
            End If
        End Select
        MemByte(Row + i) = (MemByte(Row + i) + x) And 255
    Next
End Sub

Public Function DecodePng(ByVal P As LongLong, ByVal N As LongLong, R As Raster) As Boolean
    Dim at As LongLong, size As LongLong, kind As Long, w As LongLong, h As LongLong, bits As Long, color As Long, laced As Long, z As Packed, packIn As LongLong, packed As LongLong
    Dim alphaOf(0 To 255) As Long, i As Long, k As LongLong, parts As Long, gap As Long, pass As Long, x0 As Long, y0 As Long, dx As Long, dy As Long, pw As LongLong, ph As LongLong
    Dim row As LongLong, prior As LongLong, stride As LongLong, x As LongLong, y As LongLong, tr As Long, tg As Long, tb As Long, seen As Boolean, ok As Boolean
    For i = 0 To 255: alphaOf(i) = 255: Next
    tr = -1
    at = 8
    packIn = MemAlloc(N)
    Do While at + 12 <= N
        size = Big(P + at): kind = MemLong(P + at + 4)
        If size > N - at - 12 Then size = N - at - 12
        Select Case kind
        Case &H52444849                                   ' IHDR
            If size < 13 Then Exit Do
            w = Big(P + at + 8): h = Big(P + at + 12)
            bits = MemByte(P + at + 16): color = MemByte(P + at + 17): laced = MemByte(P + at + 20)
            seen = True
        Case &H45544C50                                   ' PLTE
            For i = 0 To size \ 3 - 1
                If i > 255 Then Exit For
                k = P + at + 8 + i * 3
                R.Palette(i) = MemByte(k + 2) + MemByte(k + 1) * 256& + MemByte(k) * 65536
            Next
        Case &H534E5274                                   ' tRNS
            k = P + at + 8
            If color = 3 Then
                For i = 0 To size - 1
                    If i > 255 Then Exit For
                    alphaOf(i) = MemByte(k + i)
                Next
            ElseIf color = 0 And size >= 2 Then
                tr = MemByte(k) * 256& + MemByte(k + 1)
            ElseIf color = 2 And size >= 6 Then
                tr = MemByte(k) * 256& + MemByte(k + 1): tg = MemByte(k + 2) * 256& + MemByte(k + 3): tb = MemByte(k + 4) * 256& + MemByte(k + 5)
            End If
        Case &H54414449                                   ' IDAT
            MemCopy packIn + packed, P + at + 8, size
            packed = packed + size
        Case &H444E4549: Exit Do                          ' IEND
        End Select
        at = at + size + 12
    Loop
    Select Case color
    Case 0: parts = 1: ok = (bits = 1 Or bits = 2 Or bits = 4 Or bits = 8 Or bits = 16)
    Case 2: parts = 3: ok = (bits = 8 Or bits = 16)
    Case 3: parts = 1: ok = (bits = 1 Or bits = 2 Or bits = 4 Or bits = 8)
    Case 4: parts = 2: ok = (bits = 8 Or bits = 16)
    Case 6: parts = 4: ok = (bits = 8 Or bits = 16)
    End Select
    If Not (seen And ok And packed > 2 And laced <= 1) Then MemFree packIn: Exit Function
    If Not RasterMake(R, w, h, False) Then MemFree packIn: Exit Function
    R.Depth = 24
    z.At = packIn: z.Ends = packIn + packed
    z.OutSize = ((w * parts * bits + 7) \ 8 + 1) * h
    If laced = 1 Then z.OutSize = z.OutSize * 2 + 64 + h * 4
    z.Out = MemAlloc(z.OutSize + 16)
    gap = (parts * bits) \ 8
    If gap = 0 Then gap = 1
    DecodePng = Unpack(z) Or z.OutAt > 0
    row = z.Out
    For pass = 0 To IIf(laced = 1, 6, 0)
        x0 = 0: y0 = 0: dx = 1: dy = 1
        If laced = 1 Then
            x0 = Choose(pass + 1, 0, 4, 0, 2, 0, 1, 0): y0 = Choose(pass + 1, 0, 0, 4, 0, 2, 0, 1)
            dx = Choose(pass + 1, 8, 8, 4, 4, 2, 2, 1): dy = Choose(pass + 1, 8, 8, 8, 4, 4, 2, 2)
        End If
        pw = (w - x0 + dx - 1) \ dx: ph = (h - y0 + dy - 1) \ dy
        prior = 0
        If pw > 0 Then
            stride = (pw * parts * bits + 7) \ 8
            For y = 0 To ph - 1
                If row + stride + 1 > z.Out + z.OutSize Then Exit For
                Unfilter row + 1, prior, stride, gap, MemByte(row)
                PutRow R, row + 1, R.Bits + ((y0 + y * dy) * w + x0) * 4, pw, dx, color, bits, alphaOf, tr, tg, tb
                prior = row + 1
                row = row + stride + 1
            Next
        End If
    Next
    MemFree z.Out
    MemFree packIn
End Function

' A row of N pixels at S goes to D, Apart pixels from one another.
Private Sub PutRow(R As Raster, ByVal S As LongLong, ByVal D As LongLong, ByVal N As LongLong, ByVal Apart As Long, ByVal Color As Long, ByVal Bits As Long, _
    AlphaOf() As Long, ByVal Tr As Long, ByVal Tg As Long, ByVal Tb As Long)
    Dim x As LongLong, v As Long, a As Long, red As Long, green As Long, blue As Long, wide As Long, p As LongLong
    wide = Bits \ 8
    For x = 0 To N - 1
        a = 255
        Select Case Color
        Case 0, 3
            If Bits = 16 Then
                p = S + x * 2
                red = MemByte(p)
                If red * 256 + MemByte(p + 1) = Tr Then a = 0
            Else
                If Bits = 8 Then
                    v = MemByte(S + x)
                Else
                    v = (MemByte(S + x * Bits \ 8) \ 2 ^ (8 - Bits - (x * Bits And 7))) And (2 ^ Bits - 1)
                End If
                If Color = 0 Then
                    If v = Tr Then a = 0
                    red = v * 255 \ (2 ^ Bits - 1)
                Else
                    a = AlphaOf(v)
                    v = R.Palette(v)
                    red = v \ 65536: green = (v \ 256) And 255: blue = v And 255
                End If
            End If
            If Color = 0 Then green = red: blue = red
        Case 2
            p = S + x * 3 * wide
            red = MemByte(p): green = MemByte(p + wide): blue = MemByte(p + 2 * wide)
            If Tr >= 0 Then
                If wide = 1 Then
                    If red = Tr And green = Tg And blue = Tb Then a = 0
                ElseIf red * 256 + MemByte(p + 1) = Tr And green * 256 + MemByte(p + 3) = Tg And blue * 256 + MemByte(p + 5) = Tb Then
                    a = 0
                End If
            End If
        Case 4
            p = S + x * 2 * wide
            red = MemByte(p): green = red: blue = red: a = MemByte(p + wide)
        Case 6
            p = S + x * 4 * wide
            red = MemByte(p): green = MemByte(p + wide): blue = MemByte(p + 2 * wide): a = MemByte(p + 3 * wide)
        End Select
        If a < 255 Then R.Clear = True
        p = D + x * Apart * 4
        MemByte(p) = blue: MemByte(p + 1) = green: MemByte(p + 2) = red: MemByte(p + 3) = a
    Next
End Sub

' ---------------------------------------------------------------- a PNG file to write, whose data is not compressed

Private Sub PutBig(ByVal At As LongLong, ByVal Value As LongLong)
    MemByte(At) = Value \ 16777216
    MemByte(At + 1) = (Value \ 65536) And 255
    MemByte(At + 2) = (Value \ 256) And 255
    MemByte(At + 3) = Value And 255
End Sub

' A part of the file: its length, its kind (4 letters), N bytes that stand at At + 8 already, their check sum. Gives where the next begins.
Private Function Part(Crc() As Long, ByVal At As LongLong, ByVal Kind As Long, ByVal N As LongLong) As LongLong
    Dim c As LongLong, i As LongLong
    PutBig At, N
    MemLong(At + 4) = Kind
    c = &HFFFFFFFF^
    For i = At + 4 To At + 7 + N
        c = (c \ 256) Xor (Crc((c Xor MemByte(i)) And 255) And &HFFFFFFFF^)
    Next
    PutBig At + 8 + N, c Xor &HFFFFFFFF^
    Part = At + 12 + N
End Function

' Of W x H pixels: blue, green, red and, when Parts is 4, alpha. P: the pixels of the row on top, those of the next one are Apart bytes on. Gives a
' new block, Size bytes. The rows (a zero and the pixels) are cut into pieces of at most 65535 bytes.
Public Function EncodePng(ByVal P As LongLong, ByVal W As LongLong, ByVal H As LongLong, ByVal Parts As Long, ByVal Apart As LongLong, _
    ByRef Size As LongLong) As LongLong
    Dim crc(0 To 255) As Long, row As LongLong, raw As LongLong, rows As LongLong, x As LongLong, y As LongLong, s As LongLong, d As LongLong
    Dim at As LongLong, k As LongLong, n As LongLong, a As LongLong, b As LongLong, i As LongLong, c As LongLong
    For i = 0 To 255
        c = i
        For k = 1 To 8: c = (c \ 2) Xor (&HEDB88320^ * (c And 1)): Next
        MemLong(VarPtr(crc(i))) = MemLong(VarPtr(c))
    Next
    row = W * Parts + 1
    raw = row * H
    rows = MemAlloc(raw)
    d = rows
    For y = 0 To H - 1
        s = P + y * Apart
        d = d + 1
        For x = 1 To W
            MemByte(d) = MemByte(s + 2): MemByte(d + 1) = MemByte(s + 1): MemByte(d + 2) = MemByte(s)
            If Parts = 4 Then MemByte(d + 3) = MemByte(s + 3)
            d = d + Parts: s = s + Parts
        Next
    Next
    EncodePng = MemAlloc(100 + raw + (raw \ 65535 + 1) * 5)
    MemLongLong(EncodePng) = &HA1A0A0D474E5089^                              ' what every PNG file begins with
    PutBig EncodePng + 16, W: PutBig EncodePng + 20, H
    MemByte(EncodePng + 24) = 8                                              ' 8 bits a color; red, green and blue, 6: and alpha
    If Parts = 4 Then MemByte(EncodePng + 25) = 6 Else MemByte(EncodePng + 25) = 2
    at = Part(crc, EncodePng + 8, &H52444849, 13)                            ' IHDR
    d = at + 8
    MemInteger(d) = &H178: d = d + 2
    a = 1
    k = 0
    Do While k < raw
        n = raw - k
        If n > 65535 Then n = 65535 Else MemByte(d) = 1                      ' (the last piece)
        MemByte(d + 1) = n And 255: MemByte(d + 2) = n \ 256
        MemByte(d + 3) = 255 - (n And 255): MemByte(d + 4) = 255 - n \ 256
        MemCopy d + 5, rows + k, n
        For i = rows + k To rows + k + n - 1                                 ' Adler's check sum
            a = a + MemByte(i): b = b + a
            If (i And 4095) = 0 Then a = a Mod 65521: b = b Mod 65521
        Next
        a = a Mod 65521: b = b Mod 65521
        d = d + 5 + n
        k = k + n
    Loop
    MemFree rows
    PutBig d, b * 65536 + a
    at = Part(crc, at, &H54414449, d + 4 - at - 8)                           ' IDAT
    Size = Part(crc, at, &H444E4549, 0) - EncodePng                          ' IEND
End Function
