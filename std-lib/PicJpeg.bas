Attribute VB_Name = "PicJpeg"
' JPEG files (ITU-T T.81), baseline and progressive, with 8 bits a part: gray, color, and the four inks of printers (for Pictures.bas).
' The arithmetic is that of the reference decoder of the Independent JPEG Group, whole numbers throughout, so the pixels are those
' that Windows and most other programs show.
Option Explicit

Private Type Huffman
    Look(0 To 511) As Long        ' for the next 9 bits: length + 16 * value, 0 for a longer code
    Most(0 To 17) As Long         ' the highest code of each length, -1 when there is none
    Shift(0 To 17) As Long        ' what gives its place in Vals
    Vals(0 To 255) As Byte
End Type

Private Type Component
    Id As Long
    H As Long                     ' blocks across and down in a unit of the scan
    V As Long
    Q As Long                     ' its tables
    Dc As Long
    Ac As Long
    Pred As Long
    Across As Long                ' blocks in memory
    Down As Long
    Wide As Long                  ' its size in the picture
    High As Long
    Coefs As LongLong             ' 64 Integers for each block
    Pixels As LongLong            ' a byte each, Across * 8 in a row
End Type

Private Type Reader
    At As LongLong
    Ends As LongLong
    Hold As LongLong              ' the bits read, the newest lowest; the lowest Have are to come
    Have As Long
    Runs As Long                  ' blocks still to skip (progressive)
    Quant(0 To 3, 0 To 63) As Long
    DcTable(0 To 3) As Huffman
    AcTable(0 To 3) As Huffman
    C(0 To 3) As Component
    Count As Long
    MostH As Long
    MostV As Long
    Wide As Long
    High As Long
    Interval As Long
    Gradual As Boolean            ' progressive
    Adobe As Long                 ' how its parts mean colors, or -1
    Order(0 To 63) As Long        ' the places in a block, in the order of the file
End Type

Private Function Word(ByVal P As LongLong) As Long
    Word = MemByte(P) * 256& + MemByte(P + 1)
End Function

' ---------------------------------------------------------------- bits

' At least 25 bits are in Hold; zeros when a marker or the end is reached.
Private Sub Fill(R As Reader)
    Dim b As Long
    Do While R.Have < 25
        b = 0
        If R.At < R.Ends Then
            b = MemByte(R.At)
            If b <> 255 Then
                R.At = R.At + 1
            ElseIf R.At + 1 < R.Ends Then
                If MemByte(R.At + 1) = 0 Then R.At = R.At + 2 Else b = 0
            Else
                b = 0
            End If
        End If
        R.Hold = (R.Hold And &HFFFFFFFF^) * 256 Or b
        R.Have = R.Have + 8
    Loop
End Sub

Private Function Bits(R As Reader, ByVal Count As Long) As Long
    If Count = 0 Then Exit Function
    If R.Have < Count Then Fill R
    R.Have = R.Have - Count
    Bits = ShiftRight(R.Hold, R.Have) And (ShiftLeft(1^, Count) - 1)
End Function

' A number of Count bits with its sign.
Private Function Signed(R As Reader, ByVal Count As Long) As Long
    If Count = 0 Then Exit Function
    Signed = Bits(R, Count)
    If Signed < ShiftLeft(1^, Count - 1) Then Signed = Signed - ShiftLeft(1^, Count) + 1
End Function

Private Function NextCode(R As Reader, T As Huffman) As Long
    Dim v As Long, n As Long, code As Long, all As Long
    If R.Have < 16 Then Fill R
    all = ShiftRight(R.Hold, R.Have - 16) And 65535
    v = T.Look(all \ 128)
    If v <> 0 Then
        R.Have = R.Have - (v And 15)
        NextCode = v \ 16
        Exit Function
    End If
    For n = 10 To 16
        code = ShiftRight(all, 16 - n)
        If code <= T.Most(n) Then
            R.Have = R.Have - n
            NextCode = T.Vals((code + T.Shift(n)) And 255)
            Exit Function
        End If
    Next
    R.Have = R.Have - 16
End Function

' The table at P: how many codes of each length, then their values.
Private Sub MakeTable(T As Huffman, ByVal P As LongLong, ByVal Count As Long)
    Dim n As Long, i As Long, k As Long, code As Long, first As Long
    For i = 0 To 511: T.Look(i) = 0: Next
    For i = 0 To Count - 1: T.Vals(i) = MemByte(P + 16 + i): Next
    i = 0
    For n = 1 To 16
        T.Most(n) = -1
        T.Shift(n) = i - code
        For k = 1 To MemByte(P + n - 1)
            If n <= 9 Then
                For first = code * ShiftLeft(1^, 9 - n) To (code + 1) * ShiftLeft(1^, 9 - n) - 1
                    If first <= 511 Then T.Look(first) = n + 16 * T.Vals(i)
                Next
            End If
            T.Most(n) = code
            code = code + 1: i = i + 1
        Next
        code = code * 2
    Next
End Sub

' ---------------------------------------------------------------- the file

Public Function DecodeJpeg(ByVal P As LongLong, ByVal N As LongLong, Pic As Raster) As Boolean
    Dim r As Reader, i As Long, m As Long, size As Long, at As LongLong, seen As Boolean, ok As Boolean
    r.At = P + 2: r.Ends = P + N: r.Adobe = -1
    MakeOrder r
    Do
        ' the next marker
        Do While r.At < r.Ends
            If MemByte(r.At) = 255 Then
                If r.At + 1 >= r.Ends Then Exit Do
                m = MemByte(r.At + 1)
                If m <> 0 And m <> 255 Then Exit Do
            End If
            r.At = r.At + 1
        Loop
        If r.At + 4 > r.Ends Then Exit Do
        r.At = r.At + 2
        If m = &HD9 Then Exit Do
        If m <> 1 And (m < &HD0 Or m > &HD8) Then
            size = Word(r.At)
            at = r.At + 2
            r.At = r.At + size
            If size < 2 Or r.At > r.Ends Then Exit Do
            size = size - 2
            Select Case m
            Case &HC0, &HC1, &HC2
                If seen Then Exit Do
                r.Gradual = (m = &HC2)
                If Not ReadFrame(r, at, size) Then Exit Do
                seen = True
            Case &HC3, &HC5 To &HC7, &HC9 To &HCB, &HCD To &HCF
                Exit Do                                   ' kinds that nobody writes
            Case &HC4
                If Not ReadTables(r, at, size) Then Exit Do
            Case &HDB
                If Not ReadQuant(r, at, size) Then Exit Do
            Case &HDD
                If size >= 2 Then r.Interval = Word(at)
            Case &HEE
                If size >= 12 Then If MemLong(at) = &H626F6441 Then r.Adobe = MemByte(at + 11)
            Case &HDA
                If Not seen Then Exit Do
                If Not ReadScan(r, at, size) Then Exit Do
                ok = True
            End Select
        End If
    Loop
    If ok Then
        If RasterMake(Pic, r.Wide, r.High, False) Then
            Pic.Depth = 24
            For i = 0 To r.Count - 1: MakePixels r, r.C(i): Next
            MakeColors r, Pic
            DecodeJpeg = True
        End If
    End If
    For i = 0 To 3
        If r.C(i).Coefs <> 0 Then MemFree r.C(i).Coefs
        If r.C(i).Pixels <> 0 Then MemFree r.C(i).Pixels
    Next
End Function

' From corner to corner, to and fro.
Private Sub MakeOrder(R As Reader)
    Dim x As Long, y As Long, i As Long, up As Boolean
    up = True
    For i = 0 To 63
        R.Order(i) = y * 8 + x
        If up Then
            If x = 7 Then
                y = y + 1: up = False
            ElseIf y = 0 Then
                x = x + 1: up = False
            Else
                x = x + 1: y = y - 1
            End If
        ElseIf y = 7 Then
            x = x + 1: up = True
        ElseIf x = 0 Then
            y = y + 1: up = True
        Else
            x = x - 1: y = y + 1
        End If
    Next
End Sub

Private Function ReadQuant(R As Reader, ByVal At As LongLong, ByVal Size As Long) As Boolean
    Dim t As Long, i As Long, wide As Long
    Do While Size >= 65
        t = MemByte(At)
        wide = t \ 16 + 1
        If (t And 15) > 3 Or wide > 2 Or Size < 1 + 64 * wide Then Exit Function
        For i = 0 To 63
            If wide = 1 Then
                R.Quant(t And 15, R.Order(i)) = MemByte(At + 1 + i)
            Else
                R.Quant(t And 15, R.Order(i)) = Word(At + 1 + i * 2)
            End If
        Next
        At = At + 1 + 64 * wide: Size = Size - 1 - 64 * wide
    Loop
    ReadQuant = True
End Function

Private Function ReadTables(R As Reader, ByVal At As LongLong, ByVal Size As Long) As Boolean
    Dim t As Long, i As Long, n As Long
    Do While Size >= 17
        t = MemByte(At)
        n = 0
        For i = 1 To 16: n = n + MemByte(At + i): Next
        If (t And 15) > 3 Or t > 31 Or n > 256 Or Size < 17 + n Then Exit Function
        If t < 16 Then MakeTable R.DcTable(t), At + 1, n Else MakeTable R.AcTable(t And 15), At + 1, n
        At = At + 17 + n: Size = Size - 17 - n
    Loop
    ReadTables = True
End Function

Private Function ReadFrame(R As Reader, ByVal At As LongLong, ByVal Size As Long) As Boolean
    Dim i As Long, across As Long, down As Long
    If Size < 6 Then Exit Function
    If MemByte(At) <> 8 Then Exit Function
    R.High = Word(At + 1): R.Wide = Word(At + 3): R.Count = MemByte(At + 5)
    If R.High = 0 Or R.Wide = 0 Or R.Count < 1 Or R.Count > 4 Or R.Count = 2 Or Size < 6 + R.Count * 3 Then Exit Function
    If R.Wide * CLngLng(R.High) > MAX_PIXELS Then Exit Function
    For i = 0 To R.Count - 1
        R.C(i).Id = MemByte(At + 6 + i * 3)
        R.C(i).H = MemByte(At + 7 + i * 3) \ 16
        R.C(i).V = MemByte(At + 7 + i * 3) And 15
        R.C(i).Q = MemByte(At + 8 + i * 3)
        If R.C(i).H < 1 Or R.C(i).H > 4 Or R.C(i).V < 1 Or R.C(i).V > 4 Or R.C(i).Q > 3 Then Exit Function
        If R.C(i).H > R.MostH Then R.MostH = R.C(i).H
        If R.C(i).V > R.MostV Then R.MostV = R.C(i).V
    Next
    across = (R.Wide + 8 * R.MostH - 1) \ (8 * R.MostH)
    down = (R.High + 8 * R.MostV - 1) \ (8 * R.MostV)
    For i = 0 To R.Count - 1
        R.C(i).Across = across * R.C(i).H
        R.C(i).Down = down * R.C(i).V
        R.C(i).Wide = (R.Wide * R.C(i).H + R.MostH - 1) \ R.MostH
        R.C(i).High = (R.High * R.C(i).V + R.MostV - 1) \ R.MostV
        R.C(i).Coefs = MemAlloc(R.C(i).Across * CLngLng(R.C(i).Down) * 128)
    Next
    ReadFrame = True
End Function

' ---------------------------------------------------------------- the scans

Private Function ReadScan(R As Reader, ByVal At As LongLong, ByVal Size As Long) As Boolean
    Dim n As Long, i As Long, k As Long, who(0 To 3) As Long, first As Long, last As Long, high As Long, low As Long
    Dim across As Long, down As Long, x As Long, y As Long, h As Long, v As Long, rest As Long, p As LongLong
    If Size < 1 Then Exit Function
    n = MemByte(At)
    If n < 1 Or n > R.Count Or Size < 4 + n * 2 Then Exit Function
    For i = 0 To n - 1
        who(i) = -1
        For k = 0 To R.Count - 1
            If R.C(k).Id = MemByte(At + 1 + i * 2) Then who(i) = k
        Next
        k = who(i)
        If k < 0 Then Exit Function
        R.C(k).Dc = MemByte(At + 2 + i * 2) \ 16
        R.C(k).Ac = MemByte(At + 2 + i * 2) And 15
        If R.C(k).Dc > 3 Or R.C(k).Ac > 3 Then Exit Function
    Next
    first = MemByte(At + 1 + n * 2): last = MemByte(At + 2 + n * 2)
    high = MemByte(At + 3 + n * 2) \ 16: low = MemByte(At + 3 + n * 2) And 15
    If Not R.Gradual Then first = 0: last = 63: high = 0: low = 0
    If first > last Or last > 63 Or low > 13 Then Exit Function
    If R.Gradual And first > 0 And n > 1 Then Exit Function
    If n = 1 Then
        across = (R.C(who(0)).Wide + 7) \ 8: down = (R.C(who(0)).High + 7) \ 8
    Else
        across = R.C(0).Across \ R.C(0).H: down = R.C(0).Down \ R.C(0).V
    End If
    Restart R
    rest = R.Interval
    For y = 0 To down - 1
        For x = 0 To across - 1
            If R.Interval > 0 Then
                If rest = 0 Then
                    If Not NextPart(R) Then ReadScan = True: Exit Function
                    rest = R.Interval
                End If
                rest = rest - 1
            End If
            If n = 1 Then
                k = who(0)
                p = R.C(k).Coefs + (y * CLngLng(R.C(k).Across) + x) * 128
                ReadBlock R, R.C(k), p, first, last, high, low
            Else
                For i = 0 To n - 1
                    k = who(i)
                    For v = 0 To R.C(k).V - 1
                        For h = 0 To R.C(k).H - 1
                            p = R.C(k).Coefs + ((y * R.C(k).V + v) * CLngLng(R.C(k).Across) + x * R.C(k).H + h) * 128
                            ReadBlock R, R.C(k), p, first, last, high, low
                        Next
                    Next
                Next
            End If
        Next
    Next
    ReadScan = True
End Function

Private Sub Restart(R As Reader)
    Dim i As Long
    R.Have = 0: R.Hold = 0: R.Runs = 0
    For i = 0 To 3: R.C(i).Pred = 0: Next
End Sub

' On to the next restart marker; False when another one comes first.
Private Function NextPart(R As Reader) As Boolean
    Dim m As Long
    Do While R.At + 1 < R.Ends
        If MemByte(R.At) = 255 Then
            m = MemByte(R.At + 1)
            If m >= &HD0 And m <= &HD7 Then
                R.At = R.At + 2
                Restart R
                NextPart = True
                Exit Function
            ElseIf m <> 0 And m <> 255 Then
                Exit Function
            End If
        End If
        R.At = R.At + 1
    Loop
End Function

' What a scan has of the block at P: its places First to Last, from bit Low on (High: the lowest bit that is known already, 0 for none).
Private Sub ReadBlock(R As Reader, C As Component, ByVal P As LongLong, ByVal First As Long, ByVal Last As Long, ByVal High As Long, ByVal Low As Long)
    Dim k As Long, s As Long, run As Long, one As Long, v As Long, q As LongLong
    If High > 0 Then
        one = ShiftLeft(1^, Low)
        If First = 0 Then
            If Bits(R, 1) <> 0 Then MemInteger(P) = MemInteger(P) Or one
        Else
            Refine R, C, P, First, Last, one
        End If
        Exit Sub
    End If
    k = First
    If k = 0 Then
        s = NextCode(R, R.DcTable(C.Dc)) And 15
        C.Pred = C.Pred + Signed(R, s)
        MemInteger(P) = Clip(C.Pred * ShiftLeft(1^, Low))
        k = 1
        If R.Gradual Then Exit Sub
    End If
    If R.Runs > 0 Then R.Runs = R.Runs - 1: Exit Sub
    Do While k <= Last
        s = NextCode(R, R.AcTable(C.Ac))
        run = s \ 16: s = s And 15
        If s = 0 Then
            If run < 15 Then
                If R.Gradual Then R.Runs = ShiftLeft(1^, run) + Bits(R, run) - 1
                Exit Do
            End If
            k = k + 16
        Else
            k = k + run
            v = Signed(R, s)
            If k > 63 Then Exit Do
            MemInteger(P + R.Order(k) * 2) = Clip(v * ShiftLeft(1^, Low))
            k = k + 1
        End If
    Loop
End Sub

Private Function Clip(ByVal V As LongLong) As Integer
    If V > 32767 Then
        Clip = 32767
    ElseIf V < -32768 Then
        Clip = -32768
    Else
        Clip = V
    End If
End Function

' One bit more of the places First to Last.
Private Sub Refine(R As Reader, C As Component, ByVal P As LongLong, ByVal First As Long, ByVal Last As Long, ByVal One As Long)
    Dim k As Long, s As Long, run As Long, v As Long
    k = First
    If R.Runs = 0 Then
        Do While k <= Last
            s = NextCode(R, R.AcTable(C.Ac))
            run = s \ 16: s = s And 15
            v = 0
            If s = 0 Then
                If run < 15 Then
                    R.Runs = ShiftLeft(1^, run) + Bits(R, run)
                    Exit Do
                End If
            Else
                v = IIf(Bits(R, 1) <> 0, One, -One)
            End If
            Do While k <= Last
                If MemInteger(P + R.Order(k) * 2) <> 0 Then
                    Correct R, P + R.Order(k) * 2, One
                Else
                    If run = 0 Then Exit Do
                    run = run - 1
                End If
                k = k + 1
            Loop
            If v <> 0 And k <= 63 Then MemInteger(P + R.Order(k) * 2) = v
            k = k + 1
        Loop
    End If
    If R.Runs > 0 Then
        For k = k To Last
            If MemInteger(P + R.Order(k) * 2) <> 0 Then Correct R, P + R.Order(k) * 2, One
        Next
        R.Runs = R.Runs - 1
    End If
End Sub

Private Sub Correct(R As Reader, ByVal P As LongLong, ByVal One As Long)
    Dim v As Long
    If Bits(R, 1) = 0 Then Exit Sub
    v = MemInteger(P)
    If (Abs(v) And One) <> 0 Then Exit Sub
    If v > 0 Then MemInteger(P) = v + One Else MemInteger(P) = v - One
End Sub

' ---------------------------------------------------------------- from the coefficients to pixels

Private Sub MakePixels(R As Reader, C As Component)
    Dim x As Long, y As Long, w As LongLong, q(0 To 63) As LongLong, i As Long, work(0 To 63) As LongLong
    w = C.Across * 8^
    C.Pixels = MemAlloc(w * C.Down * 8)
    For i = 0 To 63: q(i) = R.Quant(C.Q, i): Next
    For y = 0 To C.Down - 1
        For x = 0 To C.Across - 1
            Transform C.Coefs + (y * CLngLng(C.Across) + x) * 128, VarPtr(q(0)), VarPtr(work(0)), C.Pixels + y * 8 * w + x * 8, w
        Next
    Next
    MemFree C.Coefs
    C.Coefs = 0
End Sub

' The inverse cosine transform of the block at S by the numbers at Q (Loeffler, Ligtenberg and Moschytz; 13 bits after the point):
' columns first, into Work, then rows, to the pixels at D.
Private Sub Transform(ByVal S As LongLong, ByVal Q As LongLong, ByVal Work As LongLong, ByVal D As LongLong, ByVal Wide As LongLong)
    Dim i As Long, w As LongLong, a0 As LongLong, a1 As LongLong, a2 As LongLong, a3 As LongLong, b0 As LongLong, b1 As LongLong, b2 As LongLong, b3 As LongLong
    Dim z1 As LongLong, z2 As LongLong, z3 As LongLong, z4 As LongLong, z5 As LongLong
    For i = 0 To 7
        w = Work + i * 8
        If MemInteger(S + 16) = 0 And MemInteger(S + 32) = 0 And MemInteger(S + 48) = 0 And MemInteger(S + 64) = 0 _
            And MemInteger(S + 80) = 0 And MemInteger(S + 96) = 0 And MemInteger(S + 112) = 0 Then
            z1 = MemInteger(S) * MemLongLong(Q) * 4
            MemLongLong(w) = z1: MemLongLong(w + 64) = z1: MemLongLong(w + 128) = z1: MemLongLong(w + 192) = z1
            MemLongLong(w + 256) = z1: MemLongLong(w + 320) = z1: MemLongLong(w + 384) = z1: MemLongLong(w + 448) = z1
        Else
            z2 = MemInteger(S + 32) * MemLongLong(Q + 128): z3 = MemInteger(S + 96) * MemLongLong(Q + 384)
            z1 = (z2 + z3) * 4433
            a2 = z1 - z3 * 15137: a3 = z1 + z2 * 6270
            z2 = MemInteger(S) * MemLongLong(Q): z3 = MemInteger(S + 64) * MemLongLong(Q + 256)
            a0 = (z2 + z3) * 8192: a1 = (z2 - z3) * 8192
            b0 = a0 + a3: b3 = a0 - a3: b1 = a1 + a2: b2 = a1 - a2
            a0 = MemInteger(S + 112) * MemLongLong(Q + 448): a1 = MemInteger(S + 80) * MemLongLong(Q + 320)
            a2 = MemInteger(S + 48) * MemLongLong(Q + 192): a3 = MemInteger(S + 16) * MemLongLong(Q + 64)
            z1 = a0 + a3: z2 = a1 + a2: z3 = a0 + a2: z4 = a1 + a3
            z5 = (z3 + z4) * 9633
            a0 = a0 * 2446: a1 = a1 * 16819: a2 = a2 * 25172: a3 = a3 * 12299
            z1 = z1 * -7373: z2 = z2 * -20995: z3 = z3 * -16069 + z5: z4 = z4 * -3196 + z5
            a0 = a0 + z1 + z3: a1 = a1 + z2 + z4: a2 = a2 + z2 + z3: a3 = a3 + z1 + z4
            MemLongLong(w) = Down(b0 + a3, 11): MemLongLong(w + 448) = Down(b0 - a3, 11)
            MemLongLong(w + 64) = Down(b1 + a2, 11): MemLongLong(w + 384) = Down(b1 - a2, 11)
            MemLongLong(w + 128) = Down(b2 + a1, 11): MemLongLong(w + 320) = Down(b2 - a1, 11)
            MemLongLong(w + 192) = Down(b3 + a0, 11): MemLongLong(w + 256) = Down(b3 - a0, 11)
        End If
        S = S + 2: Q = Q + 8
    Next
    For i = 0 To 7
        w = Work + i * 64
        z2 = MemLongLong(w + 16): z3 = MemLongLong(w + 48)
        z1 = (z2 + z3) * 4433
        a2 = z1 - z3 * 15137: a3 = z1 + z2 * 6270
        z2 = MemLongLong(w): z3 = MemLongLong(w + 32)
        a0 = (z2 + z3) * 8192: a1 = (z2 - z3) * 8192
        b0 = a0 + a3: b3 = a0 - a3: b1 = a1 + a2: b2 = a1 - a2
        a0 = MemLongLong(w + 56): a1 = MemLongLong(w + 40): a2 = MemLongLong(w + 24): a3 = MemLongLong(w + 8)
        z1 = a0 + a3: z2 = a1 + a2: z3 = a0 + a2: z4 = a1 + a3
        z5 = (z3 + z4) * 9633
        a0 = a0 * 2446: a1 = a1 * 16819: a2 = a2 * 25172: a3 = a3 * 12299
        z1 = z1 * -7373: z2 = z2 * -20995: z3 = z3 * -16069 + z5: z4 = z4 * -3196 + z5
        a0 = a0 + z1 + z3: a1 = a1 + z2 + z4: a2 = a2 + z2 + z3: a3 = a3 + z1 + z4
        MemByte(D) = Shade(Down(b0 + a3, 18) + 128): MemByte(D + 7) = Shade(Down(b0 - a3, 18) + 128)
        MemByte(D + 1) = Shade(Down(b1 + a2, 18) + 128): MemByte(D + 6) = Shade(Down(b1 - a2, 18) + 128)
        MemByte(D + 2) = Shade(Down(b2 + a1, 18) + 128): MemByte(D + 5) = Shade(Down(b2 - a1, 18) + 128)
        MemByte(D + 3) = Shade(Down(b3 + a0, 18) + 128): MemByte(D + 4) = Shade(Down(b3 - a0, 18) + 128)
        D = D + Wide
    Next
End Sub

' V / 2^Bits, to the nearest; also below 0 (ShiftRight takes V as a number without sign).
Private Function Down(ByVal V As LongLong, ByVal Bits As Long) As LongLong
    Down = ShiftRight(V + ShiftLeft(1^, Bits - 1) + 4611686018427387904^, Bits) - ShiftRight(4611686018427387904^, Bits)
End Function

Private Function Shade(ByVal V As LongLong) As Long
    If V < 0 Then
        Shade = 0
    ElseIf V > 255 Then
        Shade = 255
    Else
        Shade = V
    End If
End Function

' Row Y of a component, as wide as the picture, goes to D. Parts of half the size are spread smoothly, three parts of the
' nearer pixel to one of the farther.
Private Sub Spread(R As Reader, C As Component, ByVal Y As Long, ByVal D As LongLong)
    Dim s As LongLong, t As LongLong, w As LongLong, x As Long, k As Long, a As Long, b As Long, e As Long
    w = C.Across * 8^
    If C.H = R.MostH And C.V = R.MostV Then
        MemCopy D, C.Pixels + Y * w, R.Wide
    ElseIf C.H * 2 = R.MostH And (C.V = R.MostV Or C.V * 2 = R.MostV) And C.Wide > 2 Then
        If C.V = R.MostV Then
            s = C.Pixels + Y * w
            For x = 0 To R.Wide - 1
                k = x \ 2
                a = MemByte(s + k)
                If (x And 1) = 0 Then
                    If k > 0 Then a = (a * 3 + MemByte(s + k - 1) + 1) \ 4
                ElseIf k < C.Wide - 1 Then
                    a = (a * 3 + MemByte(s + k + 1) + 2) \ 4
                End If
                MemByte(D + x) = a
            Next
        Else
            k = Y \ 2
            s = C.Pixels + k * w
            If (Y And 1) = 0 Then e = k - 1 Else e = k + 1
            If e < 0 Then e = 0
            If e > C.High - 1 Then e = C.High - 1
            t = C.Pixels + e * w
            For x = 0 To R.Wide - 1
                k = x \ 2
                a = MemByte(s + k) * 3 + MemByte(t + k)
                If (x And 1) = 0 Then
                    If k > 0 Then
                        a = (a * 3 + MemByte(s + k - 1) * 3 + MemByte(t + k - 1) + 8) \ 16
                    Else
                        a = (a * 4 + 8) \ 16
                    End If
                ElseIf k < C.Wide - 1 Then
                    a = (a * 3 + MemByte(s + k + 1) * 3 + MemByte(t + k + 1) + 7) \ 16
                Else
                    a = (a * 4 + 7) \ 16
                End If
                MemByte(D + x) = a
            Next
        End If
    Else
        s = C.Pixels + (Y * C.V \ R.MostV) * w
        For x = 0 To R.Wide - 1
            MemByte(D + x) = MemByte(s + x * C.H \ R.MostH)
        Next
    End If
End Sub

' The parts together make the colors.
Private Sub MakeColors(R As Reader, Pic As Raster)
    Dim rows As LongLong, w As LongLong, x As Long, y As Long, i As Long, d As LongLong, a As Long, b As Long, c As Long, k As Long, mix As Boolean, red As Long, green As Long, blue As Long
    w = R.Wide
    rows = MemAlloc(w * 4)
    ' three parts are brightness and two colors, unless the file says they are red, green and blue
    mix = (R.Count = 3)
    If mix Then
        If R.Adobe = 0 Then mix = False
        If R.Adobe < 0 And R.C(0).Id = 82 And R.C(1).Id = 71 And R.C(2).Id = 66 Then mix = False
    ElseIf R.Count = 4 Then
        mix = (R.Adobe = 2)
    End If
    d = Pic.Bits
    For y = 0 To R.High - 1
        For i = 0 To R.Count - 1: Spread R, R.C(i), y, rows + i * w: Next
        For x = 0 To R.Wide - 1
            a = MemByte(rows + x)
            If R.Count = 1 Then
                red = a: green = a: blue = a
            Else
                b = MemByte(rows + w + x): c = MemByte(rows + 2 * w + x)
                If mix Then
                    b = b - 128: c = c - 128
                    red = Shade(a + Down(c * 91881^, 16))
                    green = Shade(a + Down(b * -22554^ - c * 46802^, 16))
                    blue = Shade(a + Down(b * 116130^, 16))
                Else
                    red = a: green = b: blue = c
                End If
                If R.Count = 4 Then
                    ' the inks: Adobe writes them turned round
                    k = MemByte(rows + 3 * w + x)
                    If R.Adobe < 0 Then red = 255 - red: green = 255 - green: blue = 255 - blue: k = 255 - k
                    red = red * k \ 255: green = green * k \ 255: blue = blue * k \ 255
                End If
            End If
            MemLong(d) = blue + green * 256& + red * 65536 Or &HFF000000
            d = d + 4
        Next
    Next
    MemFree rows
End Sub
