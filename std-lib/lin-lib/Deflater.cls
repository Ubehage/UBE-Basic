VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Deflater"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Makes bytes smaller, as RFC 1950 and 1951 say (the FlateDecode of PDF). They come piece by piece; what is ready is in the list of the caller.
' What was there before within 32 K is named by its distance and length; then come codes that are shorter the more often a value is used.
Option Explicit

Private Const REACH As Long = 32768
Private Const BUF_SIZE As Long = 98304
Private Const TOKENS As Long = 24576
Private Const LONGEST As Long = 258

Private mBuf As LongLong          ' the last bytes and those not packed yet
Private mHave As Long
Private mPos As Long              ' the first that is not packed
Private mHead As LongLong         ' for each value of three bytes: the last place that had it, + 1
Private mPrev As LongLong         ' for each place (Mod REACH): the one before with the same value
Private mTok As LongLong          ' what the block has: a byte's value, or 512 * distance + length
Private mTokens As Long
Private mHold As LongLong         ' bits that are no whole word yet
Private mBits As Long
Private mA As LongLong            ' the check sum (Adler-32)
Private mB As LongLong
Private mLenCode(0 To 258) As Byte
Private mFreq(0 To 319) As Long
Private mLens(0 To 319) As Byte
Private mCode(0 To 319) As Long

Private Sub Class_Initialize()
    Dim i As Long, k As Long, n As Long
    mBuf = MemAlloc(BUF_SIZE + 8)
    mHead = MemAlloc(REACH * 4^): MemZero mHead, REACH * 4^
    mPrev = MemAlloc(REACH * 4^)
    mTok = MemAlloc(TOKENS * 4^)
    n = 3
    For i = 0 To 27
        For k = 1 To ShiftLeft(1, ExtraLength(i))
            If n <= 258 Then mLenCode(n) = i
            n = n + 1
        Next
    Next
    mLenCode(258) = 28
    Restart
End Sub

Private Sub Class_Terminate()
    MemFree mBuf
    MemFree mHead
    MemFree mPrev
    MemFree mTok
End Sub

' How many bits follow a length's code, and the shortest length of it; the same for distances.
Private Function ExtraLength(ByVal Code As Long) As Long
    If Code >= 8 And Code < 28 Then ExtraLength = Code \ 4 - 1
End Function

Private Function FirstLength(ByVal Code As Long) As Long
    If Code < 8 Then
        FirstLength = Code + 3
    ElseIf Code = 28 Then
        FirstLength = 258
    Else
        FirstLength = ShiftLeft(4 + (Code And 3), Code \ 4 - 1) + 3
    End If
End Function

' The next bytes are packed by themselves.
Private Sub Restart()
    mHave = 0: mPos = 0: mTokens = 0: mHold = 0: mBits = 0
    mA = 1: mB = 0
End Sub

Public Sub Begin(Out As ByteList)
    MemZero mHead, REACH * 4^
    Restart
    BytesOne Out, 120
    BytesOne Out, 156
End Sub

Public Sub Feed(ByVal Address As LongLong, ByVal Count As LongLong, Out As ByteList)
    Dim n As Long
    Check Address, Count
    Do While Count > 0
        n = BUF_SIZE - mHave
        If n > Count Then n = Count
        MemCopy mBuf + mHave, Address, n
        mHave = mHave + n: Address = Address + n: Count = Count - n
        Pack mHave - LONGEST - 4, Out
        If mPos >= 2 * REACH Then Slide
    Loop
End Sub

Public Sub Finish(Out As ByteList)
    Pack mHave, Out
    WriteBlock True, Out
    If mBits > 0 Then PutBits 0, (8 - (mBits And 7)) And 7, Out
    Do While mBits > 0
        BytesOne Out, mHold And 255
        mHold = ShiftRight(mHold, 8): mBits = mBits - 8
    Loop
    BytesTwo Out, mB
    BytesTwo Out, mA
End Sub

Private Sub Check(ByVal P As LongLong, ByVal N As LongLong)
    Dim a As LongLong, b As LongLong, ends As LongLong, k As LongLong
    a = mA: b = mB
    ends = P + N
    Do While P < ends
        k = P + 5552
        If k > ends Then k = ends
        Do While P < k
            a = a + MemByte(P): b = b + a
            P = P + 1
        Loop
        a = a Mod 65521: b = b Mod 65521
    Loop
    mA = a: mB = b
End Sub

' The buffer keeps what can still be named.
Private Sub Slide()
    Dim s As Long, i As LongLong, v As Long
    s = (mPos \ REACH - 1) * REACH
    mPos = mPos - s: mHave = mHave - s
    For i = 0 To mHave - 1 Step 8: MemLongLong(mBuf + i) = MemLongLong(mBuf + s + i): Next
    For i = 0 To (REACH - 1) * 4^ Step 4
        v = MemLong(mHead + i) - s
        If v < 0 Then v = 0
        MemLong(mHead + i) = v
        v = MemLong(mPrev + i) - s
        If v < 0 Then v = 0
        MemLong(mPrev + i) = v
    Next
End Sub

' ---------------------------------------------------------------- finding what was there before

Private Function HashAt(ByVal P As Long) As LongLong
    HashAt = (((MemLong(mBuf + P) And &HFFFFFF) * 40503^) And &H3FFFC000) \ 16384 And 32767
End Function

Private Sub Remember(ByVal P As Long)
    Dim h As LongLong
    h = mHead + HashAt(P) * 4
    MemLong(mPrev + (P And 32767) * 4^) = MemLong(h)
    MemLong(h) = P + 1
End Sub

' The longest piece from before that the bytes at P begin with; 0 when there is none of three bytes or more.
Private Function Longest3(ByVal P As Long, ByRef Far As Long) As Long
    Dim q As Long, most As Long, best As Long, tries As Long, n As Long, a As LongLong, b As LongLong
    most = mHave - P
    If most > LONGEST Then most = LONGEST
    If most < 4 Then Exit Function
    best = 2
    a = mBuf + P
    q = MemLong(mHead + HashAt(P) * 4) - 1
    For tries = 1 To 48
        If q < 0 Or P - q > REACH Then Exit For
        b = mBuf + q
        If MemByte(b + best) = MemByte(a + best) Then
            n = 0
            Do While n + 8 <= most
                If MemLongLong(a + n) <> MemLongLong(b + n) Then Exit Do
                n = n + 8
            Loop
            Do While n < most
                If MemByte(a + n) <> MemByte(b + n) Then Exit Do
                n = n + 1
            Loop
            If n > best Then
                best = n: Far = P - q
                If n >= 128 Or n = most Then Exit For
            End If
        End If
        n = MemLong(mPrev + (q And 32767) * 4^) - 1
        If n >= q Then Exit For
        q = n
    Next
    If best > 2 Then Longest3 = best
End Function

Private Sub Pack(ByVal Till As Long, Out As ByteList)
    Dim n As Long, far As Long, n2 As Long, far2 As Long, k As Long, last As Long
    last = mHave - 4                                       ' (four bytes are read for the value of three)
    Do While mPos < Till
        n = Longest3(mPos, far)
        If mPos <= last Then Remember mPos
        If n > 0 And n < 32 And mPos + 1 < Till Then
            ' a longer one that begins a byte later is better
            n2 = Longest3(mPos + 1, far2)
            If n2 > n Then
                Token MemByte(mBuf + mPos), Out
                mPos = mPos + 1
                If mPos <= last Then Remember mPos
                n = n2: far = far2
            End If
        End If
        If n = 0 Then
            Token MemByte(mBuf + mPos), Out
            mPos = mPos + 1
        Else
            Token far * 512 + n, Out
            For k = IIf(n < 64, mPos + 1, mPos + n - 1) To mPos + n - 1
                If k <= last Then Remember k
            Next
            mPos = mPos + n
        End If
    Loop
End Sub

Private Sub Token(ByVal Value As Long, Out As ByteList)
    MemLong(mTok + mTokens * 4^) = Value
    mTokens = mTokens + 1
    If mTokens = TOKENS Then WriteBlock False, Out
End Sub

' ---------------------------------------------------------------- codes

Private Sub PutBits(ByVal Value As LongLong, ByVal Count As Long, Out As ByteList)
    mHold = mHold Or ShiftLeft(Value, mBits)
    mBits = mBits + Count
    If mBits >= 32 Then
        BytesRoom Out, 8
        MemLongLong(Out.At + Out.Count) = mHold
        Out.Count = Out.Count + 4
        mHold = ShiftRight(mHold, 32): mBits = mBits - 32
    End If
End Sub

Private Function DistanceCode(ByVal Far As Long, ByRef Extra As Long, ByRef First As Long) As Long
    Dim n As Long
    Far = Far - 1
    Extra = 0
    If Far < 4 Then First = Far: DistanceCode = Far: Exit Function
    n = Far
    Do While n >= 4: n = n \ 2: Extra = Extra + 1: Loop
    DistanceCode = Extra * 2 + n
    First = ShiftLeft(n, Extra)
End Function

Private Sub WriteBlock(ByVal Last As Boolean, Out As ByteList)
    Dim i As LongLong, t As Long, n As Long, c As Long, x As Long, f As Long, hl As Long, hd As Long
    For i = 0 To 319: mFreq(i) = 0: Next
    For i = mTok To mTok + (mTokens - 1) * 4^ Step 4
        t = MemLong(i)
        If t < 512 Then
            mFreq(t) = mFreq(t) + 1
        Else
            n = 257 + mLenCode(t And 511): mFreq(n) = mFreq(n) + 1
            n = 288 + DistanceCode(t \ 512, x, f): mFreq(n) = mFreq(n) + 1
        End If
    Next
    mFreq(256) = 1
    MakeCodes 0, 286, 15
    MakeCodes 288, 30, 15
    hl = 286: hd = 30
    Do While hl > 257 And mLens(hl - 1) = 0: hl = hl - 1: Loop
    Do While hd > 1 And mLens(287 + hd) = 0: hd = hd - 1: Loop
    PutBits IIf(Last, 5, 4), 3, Out
    WriteLengths hl, hd, Out
    For i = mTok To mTok + (mTokens - 1) * 4^ Step 4
        t = MemLong(i)
        If t < 512 Then
            PutBits mCode(t), mLens(t), Out
        Else
            n = t And 511
            c = mLenCode(n)
            PutBits mCode(257 + c), mLens(257 + c), Out
            If c >= 8 Then PutBits n - FirstLength(c), ExtraLength(c), Out
            c = DistanceCode(t \ 512, x, f)
            PutBits mCode(288 + c), mLens(288 + c), Out
            If x > 0 Then PutBits t \ 512 - 1 - f, x, Out
        End If
    Next
    PutBits mCode(256), mLens(256), Out
    mTokens = 0
End Sub

' The lengths of the codes, themselves in codes: 16 repeats the last one, 17 and 18 stand for zeros.
Private Sub WriteLengths(ByVal Hl As Long, ByVal Hd As Long, Out As ByteList)
    Dim all(0 To 319) As Byte, seq(0 To 319) As Long, n As Long, i As Long, k As Long, run As Long, v As Long, hc As Long
    Dim order As Variant, keep(0 To 18) As Byte, codes(0 To 18) As Long
    For i = 0 To Hl - 1: all(i) = mLens(i): Next
    For i = 0 To Hd - 1: all(Hl + i) = mLens(288 + i): Next
    i = 0
    Do While i < Hl + Hd
        v = all(i): run = 1
        Do While i + run < Hl + Hd
            If all(i + run) <> v Then Exit Do
            run = run + 1
        Loop
        i = i + run
        If v > 0 Then seq(n) = v: n = n + 1: run = run - 1
        Do While run >= 3
            If v = 0 Then
                k = IIf(run > 138, 138, run)
                If k > 10 Then seq(n) = 18 + (k - 11) * 32 Else seq(n) = 17 + (k - 3) * 32
            Else
                k = IIf(run > 6, 6, run)
                seq(n) = 16 + (k - 3) * 32
            End If
            n = n + 1: run = run - k
        Loop
        Do While run > 0: seq(n) = v: n = n + 1: run = run - 1: Loop
    Loop
    ' (the tables of the block stay: these codes are made beside them)
    Dim lens(0 To 319) As Byte, code(0 To 319) As Long
    For i = 0 To 319: lens(i) = mLens(i): code(i) = mCode(i): Next
    For i = 0 To 18: mFreq(i) = 0: Next
    For i = 0 To n - 1: mFreq(seq(i) And 31) = mFreq(seq(i) And 31) + 1: Next
    MakeCodes 0, 19, 7
    For i = 0 To 18: keep(i) = mLens(i): codes(i) = mCode(i): Next
    For i = 0 To 319: mLens(i) = lens(i): mCode(i) = code(i): Next
    order = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
    hc = 19
    Do While hc > 4 And keep(order(hc - 1)) = 0: hc = hc - 1: Loop
    PutBits Hl - 257, 5, Out
    PutBits Hd - 1, 5, Out
    PutBits hc - 4, 4, Out
    For i = 0 To hc - 1: PutBits keep(order(i)), 3, Out: Next
    For i = 0 To n - 1
        v = seq(i) And 31
        PutBits codes(v), keep(v), Out
        If v >= 16 Then PutBits seq(i) \ 32, Choose(v - 15, 2, 3, 7), Out
    Next
End Sub

' Codes of at most Most bits for the Count values from First on, by how often each is used (mFreq): their lengths and their bits, the first bit lowest.
Private Sub MakeCodes(ByVal First As Long, ByVal Count As Long, ByVal Most As Long)
    Dim used(0 To 287) As Long, w(0 To 575) As Long, up(0 To 575) As Long, n As Long, i As Long, k As Long, t As Long
    Dim a As Long, b As Long, m As Long, pair As Long
    Dim lens(0 To 40) As Long, start(0 To 16) As Long, sum As Long, c As Long, r As Long
    For i = 0 To Count - 1
        mLens(First + i) = 0
        If mFreq(First + i) > 0 Then used(n) = i: n = n + 1
    Next
    ' (two at least, so that every code has a bit)
    For i = 0 To 1
        If n < 2 And mFreq(First + i) = 0 Then
            mFreq(First + i) = 1
            For k = n To 1 Step -1: used(k) = used(k - 1): Next
            used(0) = i: n = n + 1
        End If
    Next
    For i = 1 To n - 1
        t = used(i)
        k = i - 1
        Do While k >= 0
            If mFreq(First + used(k)) <= mFreq(First + t) Then Exit Do
            used(k + 1) = used(k)
            k = k - 1
        Loop
        used(k + 1) = t
    Next
    ' a tree: the two with the least use are joined again and again
    For i = 0 To n - 1: w(i) = mFreq(First + used(i)): Next
    a = 0: b = n
    For m = n To 2 * n - 2
        For pair = 0 To 1
            If b >= m Then
                k = a: a = a + 1
            ElseIf a >= n Then
                k = b: b = b + 1
            ElseIf w(a) <= w(b) Then
                k = a: a = a + 1
            Else
                k = b: b = b + 1
            End If
            w(m) = w(m) + w(k)
            up(k) = m
        Next
    Next
    w(2 * n - 2) = 0                                      ' from here on: how deep each is
    For i = 2 * n - 3 To 0 Step -1
        w(i) = w(up(i)) + 1
        If i < n Then
            k = w(i): If k > 40 Then k = 40
            lens(k) = lens(k) + 1
        End If
    Next
    ' codes that are too long are made as long as may be; others get longer until all fit
    For i = Most + 1 To 40: lens(Most) = lens(Most) + lens(i): lens(i) = 0: Next
    For i = 1 To Most: sum = sum + ShiftLeft(lens(i), Most - i): Next
    Do While sum > ShiftLeft(1, Most)
        lens(Most) = lens(Most) - 1
        For i = Most - 1 To 1 Step -1
            If lens(i) > 0 Then lens(i) = lens(i) - 1: lens(i + 1) = lens(i + 1) + 2: Exit For
        Next
        sum = sum - 1
    Loop
    k = 0
    For i = Most To 1 Step -1
        For t = 1 To lens(i): mLens(First + used(k)) = i: k = k + 1: Next
    Next
    For i = 1 To Most
        c = (c + lens(i - 1)) * 2
        start(i) = c
    Next
    For i = 0 To Count - 1
        k = mLens(First + i)
        If k > 0 Then
            c = start(k): start(k) = c + 1
            r = 0
            For t = 1 To k: r = r * 2 + (c And 1): c = c \ 2: Next
            mCode(First + i) = r
        End If
    Next
End Sub
