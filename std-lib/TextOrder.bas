Attribute VB_Name = "TextOrder"
' Comparing text without case (vb6-lang/10-strings.md "Text comparison"): Windows' order of text, on every system.
' A sort order gives each unit its weights. A key is made of them, as Windows makes its sort keys, and the keys are compared
' byte by byte: the letters first, then the accents, then small kana and the marks that repeat, then hyphens and
' apostrophes with their places. The tables are packed in TextData.bas; how they were made: compiler/DESIGN.md "Text
' without case".
Option Explicit

' A table is 65536 Longs, one for each unit, and then:
Private Const T_CONS As Long = 262144      ' the address of the letters written with several units (CON_SIZE bytes each, in order)
Private Const T_CONN As Long = 262152      ' how many
Private Const T_EXPS As Long = 262160      ' the address of the units with several weights (EXP_SIZE bytes each)
Private Const T_BACK As Long = 262168      ' 1 when the accents count from the end of the text (French)
Private Const T_SIZE As Long = 262176

' The Long of a unit: its weight (16 bits), its accent (8 bits), its kind (4 bits), then:
Private Const FIRST_UNIT As Long = &H10000000    ' it can start a letter of several units
Private Const LATER_UNIT As Long = &H20000000    ' it can be the second unit of one
Private Const KIND_MASK As Long = &HF000000
Private Const K_NONE As Long = 0                 ' no weight at all
Private Const K_MARK As Long = &H1000000         ' an accent: added to that of the letter before it
Private Const K_LETTER As Long = &H2000000
Private Const K_KANA As Long = &H3000000
Private Const K_SMALL As Long = &H4000000        ' a small kana
Private Const K_PUNCT As Long = &H5000000        ' hyphens and apostrophes: only their places count, at the end
Private Const K_REPEAT As Long = &H6000000       ' repeats the letter before it (weight: 256 for its vowel only + the kana mark)
Private Const K_IDEO As Long = &H7000000         ' an ideograph: the weight &HFDFF comes before its own
Private Const K_THREE As Long = &H8000000        ' three bytes, no accent
Private Const K_SEVERAL As Long = &H9000000      ' several weights: the weight is a number in T_EXPS

Private Const EXP_SIZE As Long = 16        ' 8 bytes of weights, 4 accents, the bytes of weight, the accents, what is repeated (2)
Private Const CON_SIZE As Long = 24        ' 4 units, 8 bytes of weights, 4 accents, the units, the bytes of weight, the accents
Private Const PROBS As Long = 40000
Private Const X_BYTES As Long = 9000

Private Tables(0 To 127) As LongLong       ' by the number of the order: made at first use
Private LastUser As LongLong               ' the user's LCID * 65536 + its order + 1, as last looked up

' Reads a packed table: chances that adapt, 15 bits in each unit of the text.
Private Type Unpacker
    Data As LongLong
    Units As LongLong
    At As LongLong
    Acc As LongLong
    Bits As Long
    Range As LongLong
    Code As LongLong
    P As LongLong
End Type

' ---------------------------------------------------------------- which order

' The number of the order of an LCID, or -1 when it is no LCID Windows has.
Public Function OrderOfLcid(ByVal Lcid As Long) As Long
    Dim t As LongLong, lo As Long, hi As Long, k As Long, v As Long, s As String
    s = TEXT_LCIDS
    t = StrPtr(s)
    hi = Len(s) \ 3 - 1
    OrderOfLcid = -1
    Do While lo <= hi
        k = (lo + hi) \ 2
        v = UnitAt(t, k * 3) * 32768 + UnitAt(t, k * 3 + 1) - 33 * 32769
        If v = Lcid Then OrderOfLcid = UnitAt(t, k * 3 + 2) - 33: Exit Function
        If v < Lcid Then lo = k + 1 Else hi = k - 1
    Loop
End Function

' The user's LCID and order.
Public Sub UserOrder(ByRef Lcid As Long, ByRef Order As Long)
    Dim v As LongLong
    Lcid = SysTextLcid()
    v = AtomicAdd(LastUser, 0)
    If v \ 65536 <> Lcid Or v = 0 Then
        Order = OrderOfLcid(Lcid)
        If Order < 0 Or Lcid = 4096 Then Order = SysTextOrder()
        v = AtomicExchange(LastUser, CLngLng(Lcid) * 65536 + Order + 1)
    Else
        Order = CLng(v And 65535) - 1
    End If
End Sub

' The LCID of a Compare argument that is not 0: 1 and Windows' numbers for it (&H400, &H800 ...) are the user's; 2 and what is no
' LCID: error 5.
Public Sub CompareLcid(ByVal Compare As Long, ByRef Lcid As Long, ByRef Order As Long)
    If Compare = 1 Or (Compare And &HFFFFE3FF) = 0 Then UserOrder Lcid, Order: Exit Sub
    Lcid = Compare
    Order = OrderOfLcid(Compare)
    If Order < 0 Or Compare = 2 Then RaiseNumber 5
End Sub

' ---------------------------------------------------------------- comparing

' Two Strings in the user's order: -1, 0 or 1.
Public Function TextCompare(ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim lcid As Long, order As Long
    UserOrder lcid, order
    TextCompare = TextCompareIn(A, B, order)
End Function

' StrComp's comparison, by its Compare argument.
Public Function TextCompareBy(ByVal A As LongLong, ByVal B As LongLong, ByVal Compare As Long) As Long
    Dim lcid As Long, order As Long
    If Compare = 0 Then TextCompareBy = StrCompare(A, B): Exit Function
    CompareLcid Compare, lcid, order
    TextCompareBy = TextCompareIn(A, B, order)
End Function

Public Function TextCompareIn(ByVal A As LongLong, ByVal B As LongLong, ByVal Order As Long) As Long
    Dim na As LongLong, nb As LongLong, i As LongLong, j As LongLong, t As LongLong, x As Long, y As Long, d As Long, back As Boolean, marks As Boolean
    na = StrLenB(A) \ 2
    nb = StrLenB(B) \ 2
    If na = 0 Or nb = 0 Then TextCompareIn = Sgn(na - nb): Exit Function
    t = OrderTable(Order)
    If t = 0 Then TextCompareIn = KeysCompared(A, B, Order): Exit Function
    back = MemLong(t + T_BACK) <> 0
    ' letters one by one, as long as nothing else comes
    Do
        If i < na Then x = MemLong(t + UnitAt(A, i) * 4) Else x = -1
        If j < nb Then y = MemLong(t + UnitAt(B, j) * 4) Else y = -1
        If x = -1 And y = -1 Then
            If d = 0 And marks Then d = MarksCompared(t, A, na, B, nb)
            TextCompareIn = d
            Exit Function
        End If
        If x <> -1 Then
            If (x And FIRST_UNIT) <> 0 Then If Joined(t, A, i, na) <> 0 Then Exit Do
        End If
        If y <> -1 Then
            If (y And FIRST_UNIT) <> 0 Then If Joined(t, B, j, nb) <> 0 Then Exit Do
        End If
        If x <> -1 And (x And KIND_MASK) = K_NONE Then
            i = i + 1
        ElseIf y <> -1 And (y And KIND_MASK) = K_NONE Then
            j = j + 1
        ElseIf x <> -1 And (x And KIND_MASK) = K_PUNCT Then
            marks = True
            i = i + 1
        ElseIf y <> -1 And (y And KIND_MASK) = K_PUNCT Then
            marks = True
            j = j + 1
        ElseIf x <> -1 And (x And KIND_MASK) <> K_LETTER Then
            Exit Do
        ElseIf y <> -1 And (y And KIND_MASK) <> K_LETTER Then
            Exit Do
        ElseIf x = -1 Then
            TextCompareIn = -1: Exit Function
        ElseIf y = -1 Then
            TextCompareIn = 1: Exit Function
        Else
            If (x And &HFFFF&) <> (y And &HFFFF&) Then TextCompareIn = Sgn((x And &HFFFF&) - (y And &HFFFF&)): Exit Function
            If (d = 0 Or back) And (x And &HFF0000) <> (y And &HFF0000) Then d = Sgn((x And &HFF0000) - (y And &HFF0000))
            i = i + 1
            j = j + 1
        End If
    Loop
    TextCompareIn = KeysCompared(A, B, Order)
End Function

' Two texts of the same letters: their hyphens and apostrophes in order, by the letters before each (more: less) and by weight.
Private Function MarksCompared(ByVal T As LongLong, ByVal A As LongLong, ByVal NA As LongLong, ByVal B As LongLong, ByVal NB As LongLong) As Long
    Dim i As LongLong, j As LongLong, ci As LongLong, cj As LongLong, x As Long, y As Long
    Do
        x = NextMark(T, A, NA, i, ci)
        y = NextMark(T, B, NB, j, cj)
        If x < 0 Or y < 0 Then MarksCompared = Sgn(x - y): Exit Function
        If ci <> cj Then MarksCompared = Sgn(((65535 - ci) And 65535) - ((65535 - cj) And 65535)): Exit Function
        If x <> y Then MarksCompared = Sgn(x - y): Exit Function
    Loop
End Function

' The weight of the next hyphen or apostrophe from unit I on, -1 when there is none; Letters: how many came before it.
Private Function NextMark(ByVal T As LongLong, ByVal S As LongLong, ByVal N As LongLong, ByRef I As LongLong, ByRef Letters As LongLong) As Long
    Dim x As Long
    NextMark = -1
    Do While I < N
        x = MemLong(T + UnitAt(S, I) * 4)
        I = I + 1
        If (x And KIND_MASK) = K_LETTER Then
            Letters = Letters + 1
        ElseIf (x And KIND_MASK) = K_PUNCT Then
            NextMark = x And &HFFFF&
            Exit Function
        End If
    Loop
End Function

Private Function KeysCompared(ByVal A As LongLong, ByVal B As LongLong, ByVal Order As Long) As Long
    Dim ka As LongLong, kb As LongLong, n As LongLong, i As LongLong
    ka = TextKey(A, Order)
    kb = TextKey(B, Order)
    n = StrLenB(ka)
    If StrLenB(kb) < n Then n = StrLenB(kb)
    KeysCompared = Sgn(StrLenB(ka) - StrLenB(kb))
    For i = 0 To n - 1
        If MemByte(ka + i) <> MemByte(kb + i) Then
            If MemByte(ka + i) < MemByte(kb + i) Then KeysCompared = -1 Else KeysCompared = 1
            Exit For
        End If
    Next
    StrFree ka
    StrFree kb
End Function

Private Function UnitAt(ByVal S As LongLong, ByVal I As LongLong) As Long
    UnitAt = MemInteger(S + I * 2) And &HFFFF&
End Function

' The letter of several units that starts at unit I of S (N units): its place in T_CONS, or 0. The longest one counts.
Private Function Joined(ByVal T As LongLong, ByVal S As LongLong, ByVal I As LongLong, ByVal N As LongLong) As LongLong
    Dim u As Long, lo As LongLong, hi As LongLong, k As LongLong, p As LongLong, L As LongLong, j As LongLong, best As LongLong, v As Long
    If I + 1 >= N Then Exit Function
    If (MemLong(T + UnitAt(S, I + 1) * 4) And LATER_UNIT) = 0 Then Exit Function
    u = UnitAt(S, I)
    hi = MemLongLong(T + T_CONN) - 1
    ' the first one that starts with u
    Do While lo < hi
        k = (lo + hi) \ 2
        If UnitAt(MemLongLong(T + T_CONS) + k * CON_SIZE, 0) < u Then lo = k + 1 Else hi = k
    Loop
    For k = lo To MemLongLong(T + T_CONN) - 1
        p = MemLongLong(T + T_CONS) + k * CON_SIZE
        If UnitAt(p, 0) <> u Then Exit For
        L = MemByte(p + 20)
        If L > best And I + L <= N Then
            For j = 1 To L - 1
                If UnitAt(p, j) <> UnitAt(S, I + j) Then Exit For
            Next
            If j >= L Then best = L: Joined = p
        End If
    Next
End Function

' ---------------------------------------------------------------- keys

' The key of a String in an order, a new String of bytes. Two texts are the same without case when their keys are.
Public Function TextKey(ByVal S As LongLong, ByVal Order As Long) As LongLong
    Dim n As LongLong, i As LongLong, t As LongLong, x As Long, w As Long, k As LongLong, q As LongLong, base As LongLong
    Dim o As LongLong, d As LongLong, w4 As LongLong, w5 As LongLong, z As LongLong
    Dim np As LongLong, nd As LongLong, nx As LongLong, nz As LongLong, before As Long, m As LongLong, m4 As LongLong, m5 As LongLong
    n = StrLenB(S) \ 2
    t = OrderTable(Order)
    If t = 0 Then TextKey = SysTextKey(S, Order): Exit Function
    base = MemAlloc(n * 18 + 16)
    o = base
    d = o + n * 8 + 4
    w4 = d + n * 4 + 4
    w5 = w4 + n
    z = w5 + n
    before = -1
    Do While i < n
        x = MemLong(t + UnitAt(S, i) * 4)
        w = x And &HFFFF&
        If (x And FIRST_UNIT) <> 0 Then
            q = Joined(t, S, i, n)
            If q <> 0 Then
                m = MemByte(q + 21)
                MemCopy o + np, q + 8, m
                np = np + m
                m = MemByte(q + 22)
                MemCopy d + nd, q + 16, m
                nd = nd + m
                For k = i To i + MemByte(q + 20) - 1
                    x = MemLong(t + UnitAt(S, k) * 4)
                    If (x And KIND_MASK) >= K_LETTER And (x And KIND_MASK) <> K_PUNCT Then before = x
                Next
                i = i + MemByte(q + 20)
                GoTo NextUnit
            End If
        End If
        Select Case x And KIND_MASK
        Case K_LETTER
            PutWeight o, np, w
            MemByte(d + nd) = (x \ 65536) And 255
            nd = nd + 1
            before = x
        Case K_NONE
        Case K_MARK
            If nd > 0 Then
                MemByte(d + nd - 1) = (MemByte(d + nd - 1) + ((x \ 65536) And 255)) And 255
            Else
                MemByte(d) = (x \ 65536) And 255
                nd = 1
            End If
        Case K_KANA, K_SMALL
            PutWeight o, np, w
            MemByte(d + nd) = (x \ 65536) And 255
            nd = nd + 1
            If (x And KIND_MASK) = K_SMALL Then MemByte(w4 + nx) = &HC4 Else MemByte(w4 + nx) = &HC6
            MemByte(w5 + nx) = 3
            nx = nx + 1
            before = x
        Case K_PUNCT
            m = (65535 - np \ 2) And 65535
            MemByte(z + nz) = m \ 256
            MemByte(z + nz + 1) = m And 255
            MemByte(z + nz + 2) = w \ 256
            MemByte(z + nz + 3) = w And 255
            nz = nz + 4
            before = x
        Case K_IDEO
            PutWeight o, np, &HFDFF&
            PutWeight o, np, w
            MemByte(d + nd) = (x \ 65536) And 255
            nd = nd + 1
            before = x
        Case K_THREE
            PutWeight o, np, w
            MemByte(o + np) = (x \ 65536) And 255
            np = np + 1
            before = x
        Case K_SEVERAL
            q = MemLongLong(t + T_EXPS) + w * EXP_SIZE
            m = MemByte(q + 12)
            MemCopy o + np, q, m
            np = np + m
            m = MemByte(q + 13)
            MemCopy d + nd, q + 8, m
            nd = nd + m
            before = x
        Case K_REPEAT
            If before = -1 Then
                PutWeight o, np, &HFFFF&
                before = x
            Else
                m = Repeated(t, before, (w And 256) <> 0)
                PutWeight o, np, CLng(m)
                If (before And KIND_MASK) = K_THREE Then MemByte(o + np) = (before \ 65536) And 255: np = np + 1
                If m <> &HFFFF& Then MemByte(d + nd) = (x \ 65536) And 255: nd = nd + 1
                If (before And KIND_MASK) = K_KANA Or (before And KIND_MASK) = K_SMALL Then
                    If (before And KIND_MASK) = K_SMALL Then MemByte(w4 + nx) = &HC4 Else MemByte(w4 + nx) = &HC6
                    MemByte(w5 + nx) = w And 255
                    nx = nx + 1
                End If
            End If
        End Select
        i = i + 1
NextUnit:
    Loop
    If MemLong(t + T_BACK) <> 0 Then
        For k = 0 To nd \ 2 - 1
            x = MemByte(d + k)
            MemByte(d + k) = MemByte(d + nd - 1 - k)
            MemByte(d + nd - 1 - k) = x
        Next
    End If
    ' put together: the ordinary values at the end of each part are left out
    Do While nd > 0
        If MemByte(d + nd - 1) > 2 Then Exit Do
        nd = nd - 1
    Loop
    m4 = nx
    Do While m4 > 0
        If MemByte(w4 + m4 - 1) <> &HC6 Then Exit Do
        m4 = m4 - 1
    Loop
    m5 = nx
    Do While m5 > 0
        If MemByte(w5 + m5 - 1) <> 3 Then Exit Do
        m5 = m5 - 1
    Loop
    If nx > 0 Then m = m4 + m5 + 2 * nx + 4 Else m = 0
    TextKey = StrAlloc(np + nd + m + nz + 5)
    q = TextKey
    MemCopy q, o, np
    q = q + np
    MemByte(q) = 1
    MemCopy q + 1, d, nd
    q = q + nd + 1
    MemByte(q) = 1
    MemByte(q + 1) = 1
    q = q + 2
    If nx > 0 Then
        MemCopy q, w4, m4
        q = q + m4
        MemByte(q) = 255
        q = q + 1
        MemCopy q, w5, m5
        q = q + m5
        MemByte(q) = 2
        q = q + 1
        For k = 0 To 2 * nx
            If k = nx Then MemByte(q + k) = 255 Else MemByte(q + k) = &HC4
        Next
        q = q + 2 * nx + 1
        MemByte(q) = 255
        q = q + 1
    End If
    MemByte(q) = 1
    MemCopy q + 1, z, nz
    MemByte(q + 1 + nz) = 0
    MemFree base
End Function

Private Sub PutWeight(ByVal O As LongLong, ByRef N As LongLong, ByVal Weight As Long)
    MemByte(O + N) = Weight \ 256
    MemByte(O + N + 1) = Weight And 255
    N = N + 2
End Sub

' The weight that a mark repeats of the letter X before it; Vowel: of a kana only its vowel.
Private Function Repeated(ByVal T As LongLong, ByVal X As Long, ByVal Vowel As Boolean) As Long
    Dim w As Long
    w = X And &HFFFF&
    Select Case X And KIND_MASK
    Case K_PUNCT: Repeated = &H600 + w \ 256
    Case K_IDEO: Repeated = &H500 + w \ 256
    Case K_SEVERAL: Repeated = MemInteger(MemLongLong(T + T_EXPS) + w * EXP_SIZE + 14) And &HFFFF&
    Case K_REPEAT: Repeated = &HFFFF&
    Case K_KANA, K_SMALL
        Repeated = w
        If Vowel And w >= &H2202 And w <= &H224E Then
            If ((w - &H2202) And 7) <= 4 Then Repeated = &H2202 + ((w - &H2202) And 7)
        End If
    Case Else: Repeated = w
    End Select
End Function

' ---------------------------------------------------------------- the tables

' The table of an order, made by the first thread that needs it; 0 for one the system's part looks after.
Private Function OrderTable(ByVal Order As Long) As LongLong
    Dim t As LongLong, old As LongLong, base As LongLong, s As String
    t = AtomicAdd(Tables(Order), 0)
    If t = 0 Then
        s = TextOrderData(Order)
        If s = "" Then s = SysOrderData(Order)
        If s = "" Then
            t = -1
        Else
            If Order > 0 Then base = OrderTable(0)
            t = Unpacked(s, base)
        End If
        old = AtomicCompareExchange(Tables(Order), t, 0)
        If old <> 0 Then
            ' another thread was first
            If t <> -1 Then
                MemFree MemLongLong(t + T_CONS)
                MemFree MemLongLong(t + T_EXPS)
                MemFree t
            End If
            t = old
        End If
    End If
    If t <> -1 Then OrderTable = t
End Function

' The table packed in Text; Base: that of order 0, 0 for order 0 itself.
Private Function Unpacked(Text As String, ByVal Base As LongLong) As LongLong
    Dim u As Unpacker, t As LongLong, k As LongLong, n As LongLong, had As LongLong, p As LongLong, x As LongLong, j As LongLong, L As LongLong
    Dim a As LongLong
    u.Data = StrPtr(Text)
    u.Units = Len(Text)
    u.Range = 4294967295^
    u.P = MemAlloc(PROBS * 2)
    For k = 0 To PROBS - 1
        MemInteger(u.P + k * 2) = 1024
    Next
    For k = 1 To 4
        u.Code = u.Code * 256 + NextByte(u)
    Next
    t = MemAlloc(T_SIZE)
    MemLong(t + T_BACK) = Bit(u, 39998)
    ' the units with several weights
    n = Small(u, 0)
    If Base <> 0 Then had = ExpCount(Base)
    x = MemAlloc((had + n + 1) * EXP_SIZE)
    If had > 0 Then MemCopy x, MemLongLong(Base + T_EXPS), had * EXP_SIZE
    For k = had To had + n - 1
        p = x + k * EXP_SIZE
        MemByte(p + 12) = Bytes(u, p, 0, 1)
        MemByte(p + 13) = Bytes(u, p + 8, 4, 2)
        MemInteger(p + 14) = -1
        If Bit(u, 39999) = 1 Then
            j = Tree(u, X_BYTES + 256 * 9, 8) * 256
            MemInteger(p + 14) = j + Tree(u, X_BYTES + 256 * 10, 8)
        End If
    Next
    MemByte(x + (had + n) * EXP_SIZE + 12) = 255       ' the end
    MemLongLong(t + T_EXPS) = x
    UnpackUnits u, t, Base
    ' the letters of several units
    n = Small(u, 3)
    x = MemAlloc((n + 1) * CON_SIZE)
    MemLongLong(t + T_CONS) = x
    MemLongLong(t + T_CONN) = n
    For k = 0 To n - 1
        p = x + k * CON_SIZE
        L = Small(u, 4)
        a = a + Small(u, 5)
        MemInteger(p) = Signed(a)
        MemLong(t + a * 4) = MemLong(t + a * 4) Or FIRST_UNIT
        For j = 1 To L - 1
            had = Small(u, 6)
            MemInteger(p + j * 2) = Signed(had)
            If j = 1 Then MemLong(t + had * 4) = MemLong(t + had * 4) Or LATER_UNIT
        Next
        MemByte(p + 20) = L
        MemByte(p + 21) = Bytes(u, p + 8, 0, 1)
        MemByte(p + 22) = Bytes(u, p + 16, 4, 2)
    Next
    MemFree u.P
    Unpacked = t
End Function

Private Function ExpCount(ByVal T As LongLong) As LongLong
    Do While MemByte(MemLongLong(T + T_EXPS) + ExpCount * EXP_SIZE + 12) <> 255
        ExpCount = ExpCount + 1
    Loop
End Function

Private Function Signed(ByVal Unit As LongLong) As Integer
    If Unit > 32767 Then Signed = Unit - 65536 Else Signed = Unit
End Function

' The Longs of all units: runs in which the weight goes up by the same step are told by a bit each.
Private Sub UnpackUnits(ByRef U As Unpacker, ByVal T As LongLong, ByVal Base As LongLong)
    Dim k As LongLong, c As Long, ch As Long, hist As Long, same As Long, kind As Long, dw As Long, w As Long, stp As Long, big As Long, z As Long
    For k = 0 To 65535
        If Base <> 0 Then
            c = Bit(U, ch)
            ch = (ch * 2 + c) And 15
            If c = 0 Then
                MemLong(T + k * 4) = MemLong(Base + k * 4) And &HFFFFFFF
                GoTo NextUnit
            End If
        End If
        same = Bit(U, 16 + hist)
        hist = (hist * 2 + same) And 15
        If same = 0 Then
            If Bit(U, 32 + kind) = 0 Then kind = Tree(U, 64 + 16 * kind, 4)
            If Bit(U, 400 + kind) = 0 Then dw = Tree(U, 480 + 256 * kind, 8)
            z = Num(U, 5000 + 128 * (kind * 3 + big))
            If z > 511 Then
                big = 2
            ElseIf z > 15 Then
                big = 1
            Else
                big = 0
            End If
            If (z And 1) <> 0 Then stp = -((z + 1) \ 2) Else stp = z \ 2
        End If
        w = (w + stp) And &HFFFF&
        MemLong(T + k * 4) = kind * 16777216 + dw * 65536 + w
NextUnit:
    Next
End Sub

Private Function NextByte(ByRef U As Unpacker) As LongLong
    If U.Bits < 8 Then
        If U.At < U.Units Then U.Acc = U.Acc * 32768 + UnitAt(U.Data, U.At) - &H3400 Else U.Acc = U.Acc * 32768
        U.At = U.At + 1
        U.Bits = U.Bits + 15
    End If
    U.Bits = U.Bits - 8
    NextByte = (U.Acc \ Power(U.Bits)) And 255
    U.Acc = U.Acc And (Power(U.Bits) - 1)
End Function

Private Function Power(ByVal N As Long) As LongLong
    Power = 1
    Do While N > 0
        Power = Power * 2
        N = N - 1
    Loop
End Function

' The next bit, whose chance of being 0 is kept in place C.
Private Function Bit(ByRef U As Unpacker, ByVal C As Long) As Long
    Dim q As LongLong, bound As LongLong, p As Long
    q = U.P + C * 2
    p = MemInteger(q)
    bound = (U.Range \ 2048) * p
    If U.Code < bound Then
        U.Range = bound
        MemInteger(q) = p + (2048 - p) \ 16
    Else
        U.Code = U.Code - bound
        U.Range = U.Range - bound
        MemInteger(q) = p - p \ 16
        Bit = 1
    End If
    Do While U.Range < 16777216
        U.Range = U.Range * 256
        U.Code = U.Code * 256 + NextByte(U)
    Loop
End Function

Private Function Tree(ByRef U As Unpacker, ByVal C As Long, ByVal N As Long) As Long
    Dim i As Long, m As Long, top As Long
    m = 1
    top = 1
    For i = 1 To N
        m = m * 2 + Bit(U, C + m)
        top = top * 2
    Next
    Tree = m - top
End Function

' A number: how many bits it has, the two below the top one, the rest without chances.
Private Function Num(ByRef U As Unpacker, ByVal C As Long) As Long
    Dim n As Long, k As Long, r As Long
    n = Tree(U, C, 5)
    If n < 2 Then Num = n: Exit Function
    k = n - 2
    r = 2 + Bit(U, C + 32 + n)
    If k > 0 Then
        r = r * 2 + Bit(U, C + 64 + 2 * n + (r And 1))
        k = k - 1
    End If
    Do While k > 0
        U.Range = U.Range \ 2
        r = r * 2
        If U.Code >= U.Range Then U.Code = U.Code - U.Range: r = r + 1
        Do While U.Range < 16777216
            U.Range = U.Range * 256
            U.Code = U.Code * 256 + NextByte(U)
        Loop
        k = k - 1
    Loop
    Num = r
End Function

Private Function Small(ByRef U As Unpacker, ByVal C As Long) As LongLong
    Small = Num(U, X_BYTES + 5120 + 128 * C)
End Function

' Weights or accents to Address, with how many there are first.
Private Function Bytes(ByRef U As Unpacker, ByVal Address As LongLong, ByVal C As Long, ByVal Counts As Long) As Byte
    Dim i As Long, n As Long, last As Long, v As Long
    n = Small(U, Counts)
    For i = 0 To n - 1
        v = Tree(U, X_BYTES + 256 * (C + (i And 1) * 2 - (last = 14)), 8)
        MemByte(Address + i) = v
        If (i And 1) = 0 Then last = v Else last = 0
    Next
    Bytes = n
End Function
