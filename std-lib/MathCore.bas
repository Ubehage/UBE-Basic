Attribute VB_Name = "MathCore"
' Exp, Log, ^, Sin, Cos, Tan and Atn: the nearest Double, the same bits on every system (vb6-lang/11-numbers.md).
' Everything is worked out in whole numbers; compiler/DESIGN.md "Math functions" explains the design.
'
' A pair (X1, X0) is the number X1 * 2^62 + X0, both below 2^62: 124 bits. "Of 1" means in units of 2^-124.
' MulHigh(A, B) is A * B \ 2^62, MulLow(A, B) the lower 62 bits of it; ShiftLeft(V, S) keeps the lower 62 bits;
' BitLength(V) is the number of bits of V (the compiler makes a few instructions of each).
'
' A big number (Big...) is N limbs of 30 bits, a Long each, lowest first; the last limb is its whole part, so
' its last bit is worth 2^-(30 * (N - 1)).
Option Explicit

Private Const B62 As LongLong = 4611686018427387904^
Private Const M62 As LongLong = 4611686018427387903^

' The tables, made at first use: pairs (upper, lower), 16 bytes each.
Private Const T_E1 As Long = 0          ' e^(i / 64), i = 0 to 44, in units of 2^-123
Private Const T_E2 As Long = 720        ' e^(j / 4096) - 1, j = 0 to 63
Private Const T_L1 As Long = 1744       ' ln(256 / P(i)), i = 0 to 63
Private Const T_L2 As Long = 2768       ' ln(65536 / Q(j)), j = 0 to 127
Private Const T_LN2 As Long = 4816
Private Const T_RN As Long = 4832       ' 1 / n, n = 0 to 10 (from 2)
Private Const T_FN As Long = 5008       ' 1 / n!, n = 0 to 8 (from 2)
Private Const T_P As Long = 5152        ' P(i): 256 / (1 + i / 64), rounded up (a LongLong each)
Private Const T_Q As Long = 5664        ' Q(j): 65536 / (1 + j / 4096), rounded up
Private Const T_SIZE As Long = 6688
Private Const T_LIMBS As Long = 7       ' the big numbers they are made from: 180 bits

' 2 / pi, 310 bits
Private Const TP1 As LongLong = 2935890503282001226^
Private Const TP2 As LongLong = 2288520740914548188^
Private Const TP3 As LongLong = 247005658240585281^
Private Const TP4 As LongLong = 143641726649547717^
Private Const TP5 As LongLong = 1760284149564871540^
' pi / 4 and pi / 2 - 1, 124 bits
Private Const QP1 As LongLong = 3622009729038561421^
Private Const QP0 As LongLong = 886195551757779405^
Private Const HP1 As LongLong = 2632333439649734938^
Private Const HP0 As LongLong = 1772391103515558810^

' The table of Sin, Cos, Tan and Atn, made at first use.
Private Const C_SIN As Long = 0         ' sin(i / 64), i = 0 to 50 (a LongLong each)
Private Const C_COS As Long = 408       ' cos(i / 64), i = 0 to 50
Private Const C_ATN As Long = 816       ' atn(i / 64), i = 0 to 63 (pairs, 16 bytes each)
Private Const C_FN As Long = 1840       ' 1 / n!, n = 0 to 31 (pairs, from 2)
Private Const C_RN As Long = 2352       ' 1 / n, n = 0 to 21 (pairs, from 2)
Private Const C_SIZE As Long = 2704

Private MathTable As LongLong
Private CircleTable As LongLong

' ---------------------------------------------------------------- the functions

Public Function MathExp(ByVal X As Double) As Double
    Dim f As LongLong, e As Long, s As Long, v2 As LongLong, v1 As LongLong, v0 As LongLong
    Dim n As Long, w As LongLong, r As Double
    If X > 709.8 Then RaiseNumber 6
    If X < -745.2 Then Exit Function
    If Not Parts(X, f, e) Then
        If X = 0 Then MathExp = 1 Else MathExp = X
        Exit Function
    End If
    If e < -107 Then MathExp = 1: Exit Function
    ' |X| exactly, as v2 + (v1, v0) of 1
    s = e + 124
    If s < 62 Then
        v0 = ShiftLeft(f, s)
        v1 = ShiftRight(f, 62 - s)
    Else
        v1 = ShiftLeft(f, s - 62)
        v2 = ShiftRight(f, 124 - s)
    End If
    If ExpNearest(X < 0, v2, v1, v0, 4096, False, r) Then MathExp = r: Exit Function
    ' too close to halfway between two Doubles: with more and more digits
    Parts X, f, e
    n = 10
    Do
        w = MemAlloc(n * 24)
        BigFromWhole w, n, f, e
        If BigExpRound(w, n, X < 0, False, 24, r) Then Exit Do
        MemFree w
        n = n * 2
    Loop
    MemFree w
    MathExp = r
End Function

Public Function MathLog(ByVal X As Double) As Double
    Dim f As LongLong, e As Long, v2 As LongLong, v1 As LongLong, v0 As LongLong, neg As Boolean
    Dim a1 As LongLong, a0 As LongLong, er As LongLong, ex As Long, n As Long, w As LongLong, r As Double, tb As Long, ok As Boolean
    If Not X > 0 Then RaiseNumber 5
    If X = 1 Then Exit Function
    If Not Parts(X, f, e) Then MathLog = X: Exit Function
    If LnQuick(f, e + 52, r) Then MathLog = r: Exit Function
    LnFast f, e + 52, v2, v1, v0, neg
    ex = Normalize(v2, v1, v0, a1, a0)
    er = 64
    If ex < -57 Then er = er + ShiftLeft(1, -57 - ex)
    If RoundPair(neg, a1, a0, ex, er, r) Then MathLog = r: Exit Function
    n = 10
    Do
        w = MemAlloc(n * 24)
        BigLn w, n, f, e + 52, neg
        tb = BigTop(w, n)
        ok = BigRound(w, n, tb, 30 * (n - 1), 24, neg, r)
        MemFree w
        If ok Then Exit Do
        n = n * 2
    Loop
    MathLog = r
End Function

' (2 ^ Bits) ^ N: 2 ^ n and the like, which the compiler asks for when it sees the 2 and a whole n.
Public Function TwoTo(ByVal N As LongLong, ByVal Bits As LongLong) As Double
    If N < -1100 Then Exit Function
    If N < 1100 Then N = N * Bits
    If N > 1023 Then RaiseNumber 6
    If N >= -1022 Then
        MemLongLong(VarPtr(TwoTo)) = (N + 1023) * 4503599627370496^
    ElseIf N >= -1074 Then
        MemLongLong(VarPtr(TwoTo)) = ShiftLeft(1, N + 1074)
    End If
End Function

' X ^ Y (VB6's rules, vb6-lang/01-language.md "Exponent ^").
Public Function Power(ByVal X As Double, ByVal Y As Double) As Double
    Dim fx As LongLong, ex As Long, fy As LongLong, ey As Long, neg As Boolean, up As Boolean
    Dim f As LongLong, e As Long, g As LongLong, h As Long, s As LongLong, v As LongLong, k As LongLong, i As Long
    If Y = 2 Then Power = X * X: Exit Function
    If Y = 1 Then Power = X: Exit Function
    If Y = 0 Then Power = 1: Exit Function
    If X = 0 Then
        If Y < 0 Then RaiseNumber 5
        Exit Function
    End If
    If Not Parts(X, fx, ex) Then RaiseNumber 6
    If Not Parts(Y, fy, ey) Then RaiseNumber 6
    ' Y = g * 2^h, g odd
    i = BitLength(fy And -fy) - 1
    g = ShiftRight(fy, i)
    h = ey + i
    If X < 0 Then
        If h < 0 Then RaiseNumber 5
        neg = (h = 0)
        X = -X
    End If
    If X = 1 Then
        If neg Then Power = -1 Else Power = 1
        Exit Function
    End If
    up = (X > 1) = (Y > 0)          ' the result is above 1
    If ey >= 11 Then                ' |Y| >= 2^63, and |ln X| > 2^-54
        If up Then RaiseNumber 6
        Exit Function
    End If
    If Y = 0.5 Then Power = Sqr(X): Exit Function
    ' powers that a whole number of up to 62 bits holds exactly, so also all that lie halfway: X = f * 2^e, f odd,
    ' after as many square roots as Y has bits after its point
    If h >= -10 Then
        i = BitLength(fx And -fx) - 1
        f = ShiftRight(fx, i)
        e = ex + i
        Do While h < 0
            If (e And 1) <> 0 Then Exit Do
            s = Sqr(f)
            If s * s <> f Then Exit Do
            f = s
            e = e \ 2
            h = h + 1
        Loop
        If h >= 0 And (f = 1 Or Y > 0) Then
            k = ShiftLeft(g, h)     ' below 2^62 when h is 0; a large one is beyond every Double for f = 1
            If f = 1 Then
                If h > 12 Or k > 2200 Then
                    If up Then RaiseNumber 6
                    Exit Function
                End If
                If Y < 0 Then k = -k
                e = e * k
                If e < -1100 Then Exit Function
                Power = FloatOf(neg, 2305843009213693952^, e - 61)
                If Power = 0 Then Power = 0           ' never -0
                Exit Function
            ElseIf h <= 6 And k < 40 Then
                v = f
                For i = 2 To k
                    If v > M62 \ f Then v = 0: Exit For
                    v = v * f
                Next
                If v > 0 Then
                    e = e * k
                    ShiftUp v, e
                    If e < -1140 Then Exit Function
                    Power = FloatOf(neg, v, e)
                    If Power = 0 Then Power = 0       ' never -0
                    Exit Function
                End If
            End If
        End If
    End If
    Power = PowerGeneral(fx, ex, fy, ey, Y < 0, neg, up)
End Function

' (FX * 2^EX) ^ (+-FY * 2^EY), which is no whole number of 62 bits or fewer.
Private Function PowerGeneral(ByVal FX As LongLong, ByVal EX As Long, ByVal FY As LongLong, ByVal EY As Long, ByVal YNeg As Boolean, _
    ByVal Neg As Boolean, ByVal Up As Boolean) As Double
    Dim v2 As LongLong, v1 As LongLong, v0 As LongLong, ln As Boolean, a1 As LongLong, a0 As LongLong, c1 As LongLong, c0 As LongLong
    Dim z As Long, er As LongLong, r As Double, n As Long, w As LongLong, q As LongLong, s As Long
    LnFast FX, EX + 52, v2, v1, v0, ln
    z = Normalize(v2, v1, v0, a1, a0)
    ' |ln X| * |Y| = (c1, c0) * 2^(z - 62)
    MulPair a1, a0, FY * 512, 0, c1, c0
    z = z + EY - 9 + 62
    If z >= -50 Then
        If Up Then RaiseNumber 6
        Exit Function
    End If
    ' as v2 + (v1, v0) of 1
    s = -62 - z
    If s < 0 Then
        v2 = ShiftRight(c1, 62 + s)
        v1 = ShiftLeft(c1, -s) Or ShiftRight(c0, 62 + s)
        v0 = ShiftLeft(c0, -s)
    Else
        v2 = 0
        If s < 62 Then
            v1 = ShiftRight(c1, s)
            v0 = ShiftRight(c0, s)
            If s > 0 Then v0 = v0 Or ShiftLeft(c1, 62 - s)
        Else
            v1 = 0
            v0 = 0
            If s < 124 Then v0 = ShiftRight(c1, s - 62)
        End If
    End If
    If v2 > 750 Then
        If Up Then RaiseNumber 6
        Exit Function
    End If
    ' ln X is less than 2^-119 off, so the result's lower half less than 2^4 * |Y|, and 2^12 for the rest
    If EY + 53 + 4 < 60 Then
        er = 4096
        If EY + 57 > 0 Then er = er + ShiftLeft(1, EY + 57)
        If ExpNearest(Not Up, v2, v1, v0, er, Neg, r) Then PowerGeneral = r: Exit Function
    End If
    n = 10
    Do
        w = MemAlloc(n * 24)
        q = MemAlloc((n + 2) * 4)
        BigLn w, n, FX, EX + 52, ln
        BigMulWhole q, w, n, FY
        BigShift w, n, q, n + 2, EY
        MemFree q
        s = EY + 53
        If s < 0 Then s = 0
        If BigExpRound(w, n, Not Up, Neg, 24 + s, r) Then Exit Do
        MemFree w
        n = n * 2
    Loop
    MemFree w
    PowerGeneral = r
End Function

' ---------------------------------------------------------------- Doubles

' Runtime.FloatParts, here so that it becomes a part of the code that calls it.
Private Function Parts(ByVal D As Double, ByRef F As LongLong, ByRef E As Long) As Boolean
    Dim b As LongLong
    b = MemLongLong(VarPtr(D)) And 9223372036854775807^
    E = ShiftRight(b, 52) - 1075
    F = (b And 4503599627370495^) Or 4503599627370496^
    If E > -1075 And E < 972 Then Parts = True Else Parts = FloatParts(D, F, E)
End Function

' V * 2^E (V from 2^60 up, its last bit set) as the nearest Double; error 6 when it is too large.
Private Function Assemble(ByVal Neg As Boolean, ByVal V As LongLong, ByVal E As Long) As Double
    Dim d As Double
    If E > -1080 And E < 960 Then
        d = V
        MemLongLong(VarPtr(d)) = MemLongLong(VarPtr(d)) + E * 4503599627370496^
        If Neg Then Assemble = -d Else Assemble = d
    Else
        d = FloatOf(Neg, V, E)
        If d <> 0 Then Assemble = d         ' never -0
    End If
End Function

' ---------------------------------------------------------------- 124 bits

' (R1, R0) = (A1, A0) * (B1, B0) \ 2^124, up to 3 too small.
Private Sub MulPair(ByVal A1 As LongLong, ByVal A0 As LongLong, ByVal B1 As LongLong, ByVal B0 As LongLong, _
    ByRef R1 As LongLong, ByRef R0 As LongLong)
    Dim t As LongLong, h As LongLong
    h = MulHigh(A1, B1)
    t = MulLow(A1, B1) + MulHigh(A1, B0)
    h = h + ShiftRight(t, 62)
    t = (t And M62) + MulHigh(A0, B1)
    R1 = h + ShiftRight(t, 62)
    R0 = t And M62
End Sub

' (A1, A0) = (A1, A0) + (B1, B0)
Private Sub AddPair(ByRef A1 As LongLong, ByRef A0 As LongLong, ByVal B1 As LongLong, ByVal B0 As LongLong)
    Dim t As LongLong
    t = A0 + B0
    A1 = A1 + B1 + ShiftRight(t, 62)
    A0 = t And M62
End Sub

' (A1, A0) = (B1, B0) - (A1, A0), which is not below 0
Private Sub SubFrom(ByRef A1 As LongLong, ByRef A0 As LongLong, ByVal B1 As LongLong, ByVal B0 As LongLong)
    Dim t As LongLong
    t = B0 - A0
    A1 = B1 - A1
    If t < 0 Then t = t + B62: A1 = A1 - 1
    A0 = t
End Sub

' V2 + (V1, V0) of 1 as (A1, A0) * 2^(result - 62), A1 at least 2^61.
Private Function Normalize(ByVal V2 As LongLong, ByVal V1 As LongLong, ByVal V0 As LongLong, ByRef A1 As LongLong, ByRef A0 As LongLong) As Long
    Dim b As Long
    If V2 > 0 Then
        b = BitLength(V2)
        A1 = ShiftLeft(V2, 62 - b) Or ShiftRight(V1, b)
        A0 = ShiftLeft(V1, 62 - b) Or ShiftRight(V0, b)
        Normalize = b - 62
    Else
        b = BitLength(V1)
        A1 = ShiftLeft(V1, 62 - b) Or ShiftRight(V0, b)
        A0 = ShiftLeft(V0, 62 - b)
        Normalize = b - 124
    End If
End Function

' |ln(M * 2^(E - 52))| as V2 + (V1, V0) of 1, less than 2^-119 off (and 2^-123 of its value); Neg: the
' logarithm is below 0. M from 2^52 up to 2^53.
' M * P(i) * Q(j) is 1 + z with z from 0 up to 2^-11.9, exactly; ln(1 + z) is a short series.
Private Sub LnFast(ByVal M As LongLong, ByVal E As Long, ByRef V2 As LongLong, ByRef V1 As LongLong, ByRef V0 As LongLong, ByRef Neg As Boolean)
    Dim tb As LongLong, i As Long, j As Long, t As LongLong, q As LongLong, z1 As LongLong, z0 As LongLong, l As LongLong
    Dim q1 As LongLong, q0 As LongLong, n As Long, s1 As LongLong, s0 As LongLong, k As LongLong, a As LongLong
    tb = Tables()
    i = ShiftRight(M, 46) And 63
    t = M * MemLongLong(tb + T_P + i * 8)
    j = ShiftRight(t - 1152921504606846976^, 48)
    q = MemLongLong(tb + T_Q + j * 8)
    l = MulLow(t, q)
    z1 = (MulHigh(t, q) - 16384) * 281474976710656^ + ShiftRight(l, 14)
    z0 = (l And 16383) * 281474976710656^
    ' z - z * z * (1/2 - z * (1/3 - ... z * 1/10)), the small terms in 62 bits
    q1 = MemLongLong(tb + T_RN + 160)
    For n = 9 To 6 Step -1
        q1 = MemLongLong(tb + T_RN + n * 16) - MulHigh(z1, q1)
    Next
    For n = 5 To 2 Step -1
        MulPair z1, z0, q1, q0, q1, q0
        SubFrom q1, q0, MemLongLong(tb + T_RN + n * 16), MemLongLong(tb + T_RN + n * 16 + 8)
    Next
    MulPair z1, z0, q1, q0, q1, q0
    MulPair z1, z0, q1, q0, s1, s0
    SubFrom s1, s0, z1, z0
    a = tb + T_L1 + i * 16
    AddPair s1, s0, MemLongLong(a), MemLongLong(a + 8)
    a = tb + T_L2 + j * 16
    AddPair s1, s0, MemLongLong(a), MemLongLong(a + 8)
    Neg = E < 0
    V2 = 0
    If E = 0 Then V1 = s1: V0 = s0: Exit Sub
    ' and E * ln 2
    k = Abs(E)
    TimesLn2 tb, k, V2, V1, V0
    If Neg Then
        If V1 < s1 Or (V1 = s1 And V0 < s0) Then V1 = V1 + B62: V2 = V2 - 1
        SubFrom s1, s0, V1, V0
        V1 = s1
        V0 = s0
    Else
        AddPair V1, V0, s1, s0
        If V1 >= B62 Then V1 = V1 - B62: V2 = V2 + 1
    End If
End Sub

' The nearest Double R to ln(M * 2^(E - 52)) worked out as LnFast does, but in 62 bits. False when that is not
' enough: for 1 number in 20 or so, and near 1.
Private Function LnQuick(ByVal M As LongLong, ByVal E As Long, ByRef R As Double) As Boolean
    Dim tb As LongLong, i As Long, j As Long, t As LongLong, q As LongLong, z As LongLong, n As Long, k As LongLong
    Dim v2 As LongLong, v1 As LongLong, v0 As LongLong, b As Long, er As LongLong
    tb = Tables()
    i = ShiftRight(M, 46) And 63
    t = M * MemLongLong(tb + T_P + i * 8)
    j = ShiftRight(t - 1152921504606846976^, 48)
    q = MemLongLong(tb + T_Q + j * 8)
    z = (MulHigh(t, q) - 16384) * 281474976710656^ + ShiftRight(MulLow(t, q), 14)
    q = MemLongLong(tb + T_RN + 80)
    For n = 4 To 2 Step -1
        q = MemLongLong(tb + T_RN + n * 16) - MulHigh(z, q)
    Next
    z = z - MulHigh(z, MulHigh(z, q)) + MemLongLong(tb + T_L1 + i * 16) + MemLongLong(tb + T_L2 + j * 16)
    If E = 0 Then
        v1 = z
    Else
        k = Abs(E)
        TimesLn2 tb, k, v2, v1, v0
        If E > 0 Then
            v1 = v1 + z
            If v1 >= B62 Then v1 = v1 - B62: v2 = v2 + 1
        Else
            v1 = v1 - z
            If v1 < 0 Then v1 = v1 + B62: v2 = v2 - 1
        End If
    End If
    ' v2 + v1 of 1 (in units of 2^-62) is less than 8 units off
    If v2 > 0 Then
        b = BitLength(v2)
        v1 = ShiftLeft(v2, 62 - b) Or ShiftRight(v1, b)
        er = 8
        b = b + 62
    Else
        b = BitLength(v1)
        If b < 57 Then Exit Function
        v1 = ShiftLeft(v1, 62 - b)
        er = ShiftLeft(8, 62 - b)
    End If
    LnQuick = RoundBetween(E < 0, v1 - er, v1 + er, b - 124, R)
End Function

Private Sub TimesLn2(ByVal Tb As LongLong, ByVal K As LongLong, ByRef V2 As LongLong, ByRef V1 As LongLong, ByRef V0 As LongLong)
    Dim h As LongLong, l As LongLong
    h = MemLongLong(Tb + T_LN2)
    l = MemLongLong(Tb + T_LN2 + 8)
    V2 = MulHigh(K, h)
    V0 = MulLow(K, l)
    V1 = MulLow(K, h) + MulHigh(K, l)
    If V1 >= B62 Then V1 = V1 - B62: V2 = V2 + 1
End Sub

' e^V (with a sign, RNeg) as the nearest Double R, V = +-(V2 + (V1, V0) of 1) and |V| below 1100. Er: how far off the
' result may be, in units of 2^-123 of it (4096 for what is done here, and what the caller knows about V).
' False when that leaves two possible Doubles.
' V = k * ln 2 + i / 64 + j / 4096 + w, w below 2^-12: two tables and a short series, first in 62 bits, which is
' enough for all but 1 number in 40 or so, then in 124.
Private Function ExpNearest(ByVal Neg As Boolean, ByVal V2 As LongLong, ByVal V1 As LongLong, ByVal V0 As LongLong, _
    ByVal Er As LongLong, ByVal RNeg As Boolean, ByRef R As Double) As Boolean
    Dim H As LongLong, L As LongLong, m As LongLong, g As LongLong
    Dim tb As LongLong, k As Long, c2 As LongLong, c1 As LongLong, c0 As LongLong, l1 As LongLong, l0 As LongLong
    Dim p1 As LongLong, p0 As LongLong, n As Long, w1 As LongLong, u1 As LongLong, u0 As LongLong, t1 As LongLong, t0 As LongLong
    tb = Tables()
    l1 = MemLongLong(tb + T_LN2)
    l0 = MemLongLong(tb + T_LN2 + 8)
    k = Int((V2 + V1 / 4611686018427387904#) * 1.4426950408889634)
    TimesLn2 tb, k, c2, c1, c0
    ' the rest, in (c1, c0), from 0 up to ln 2
    If V2 < c2 Or (V2 = c2 And (V1 < c1 Or (V1 = c1 And V0 < c0))) Then
        k = k - 1
        TimesLn2 tb, k, c2, c1, c0
    End If
    If V2 > c2 Then V1 = V1 + B62
    SubFrom c1, c0, V1, V0
    If c1 > l1 Or (c1 = l1 And c0 >= l0) Then
        k = k + 1
        SubFrom l1, l0, c1, c0
        c1 = l1
        c0 = l0
        l1 = MemLongLong(tb + T_LN2)
        l0 = MemLongLong(tb + T_LN2 + 8)
    End If
    If Neg Then
        k = -k
        If c1 <> 0 Or c0 <> 0 Then
            k = k - 1
            SubFrom c1, c0, l1, l0
        End If
    End If
    w1 = c1 And 1125899906842623^
    m = tb + T_E2 + (ShiftRight(c1, 50) And 63) * 16
    g = tb + T_E1 + ShiftRight(c1, 56) * 16
    ' u = e^w - 1 = w + w * w * (1/2! + w * (1/3! + ...)), and (1 + u) * (1 + t) - 1 = u + t + u * t
    p1 = 768614336404564650^ + MulHigh(w1, 192153584101141162^)      ' 1/3!, 1/4!
    p1 = 2305843009213693952^ + MulHigh(w1, p1)
    u1 = w1 + MulHigh(w1, MulHigh(w1, p1))
    t1 = MemLongLong(m)
    u1 = u1 + t1 + MulHigh(u1, t1)
    H = MemLongLong(g)
    H = H + MulHigh(H, u1)
    ' (H is from 0 to 9 too small)
    If RoundBetween(RNeg, H - 2, H + 10, k - 61, R) Then ExpNearest = True: Exit Function
    ' the same in 124 bits, up to w * 1/8!
    p1 = MemLongLong(tb + T_FN + 128)
    For n = 7 To 6 Step -1
        p1 = MemLongLong(tb + T_FN + n * 16) + MulHigh(w1, p1)
    Next
    For n = 5 To 2 Step -1
        MulPair w1, c0, p1, p0, p1, p0
        AddPair p1, p0, MemLongLong(tb + T_FN + n * 16), MemLongLong(tb + T_FN + n * 16 + 8)
    Next
    MulPair w1, c0, p1, p0, p1, p0
    MulPair w1, c0, p1, p0, u1, u0
    AddPair u1, u0, w1, c0
    t0 = MemLongLong(m + 8)
    MulPair u1, u0, t1, t0, p1, p0
    AddPair u1, u0, t1, t0
    AddPair u1, u0, p1, p0
    ' e^(i / 64) * (1 + u)
    H = MemLongLong(g)
    L = MemLongLong(g + 8)
    MulPair H, L, u1, u0, p1, p0
    AddPair H, L, p1, p0
    ExpNearest = RoundPair(RNeg, H, L, k - 61, Er, R)
End Function

' (H, L) * 2^(E - 62) as the nearest Double R, given that it is less than Er (in units of L, below 2^62) off.
' False when that leaves two possible Doubles.
Private Function RoundPair(ByVal Neg As Boolean, ByVal H As LongLong, ByVal L As LongLong, ByVal E As Long, ByVal Er As LongLong, _
    ByRef R As Double) As Boolean
    Dim lo As LongLong, hi As LongLong
    lo = H
    hi = H
    If L < Er Then lo = lo - 1
    If L >= B62 - Er Then hi = hi + 1
    RoundPair = RoundBetween(Neg, lo, hi, E, R)
End Function

' A number between Lo * 2^E and (Hi + 1) * 2^E, about 2^61 to 2^62 times 2^E, as the nearest Double R. False
' when both ends give different ones.
Private Function RoundBetween(ByVal Neg As Boolean, ByVal Lo As LongLong, ByVal Hi As LongLong, ByVal E As Long, ByRef R As Double) As Boolean
    Dim s As Long, half As LongLong
    ' the Double's last bit is worth 2^(E + s)
    s = 9
    If -1074 - E > s Then s = -1074 - E
    If s >= 63 Then
        ' below half of the smallest Double
        If s = 63 And Hi >= B62 Then Exit Function
        R = 0
        RoundBetween = True
        Exit Function
    End If
    half = ShiftLeft(1, s - 1)
    If ShiftRight(Lo + half, s) <> ShiftRight(Hi + half, s) Then Exit Function
    ' (exactly halfway never comes here, so there is always a rest)
    R = Assemble(Neg, Lo Or 1, E)
    RoundBetween = True
End Function

' ---------------------------------------------------------------- big numbers

Private Sub BigZero(ByVal D As LongLong, ByVal N As Long)
    Dim i As Long
    For i = 0 To N - 1
        MemLong(D + i * 4) = 0
    Next
End Sub

Private Sub BigCopy(ByVal D As LongLong, ByVal A As LongLong, ByVal N As Long)
    Dim i As Long
    For i = 0 To N - 1
        MemLong(D + i * 4) = MemLong(A + i * 4)
    Next
End Sub

Private Function BigIsZero(ByVal A As LongLong, ByVal N As Long) As Boolean
    Dim i As Long
    For i = 0 To N - 1
        If MemLong(A + i * 4) <> 0 Then Exit Function
    Next
    BigIsZero = True
End Function

Private Function BigLess(ByVal A As LongLong, ByVal B As LongLong, ByVal N As Long) As Boolean
    Dim i As Long
    For i = N - 1 To 0 Step -1
        If MemLong(A + i * 4) <> MemLong(B + i * 4) Then BigLess = MemLong(A + i * 4) < MemLong(B + i * 4): Exit Function
    Next
End Function

' D = D + A
Private Sub BigPlus(ByVal D As LongLong, ByVal A As LongLong, ByVal N As Long)
    Dim i As Long, c As Long
    For i = 0 To N - 1
        c = c + MemLong(D + i * 4) + MemLong(A + i * 4)
        MemLong(D + i * 4) = c And 1073741823
        c = c \ 1073741824
    Next
End Sub

' D = A - B, not below 0
Private Sub BigMinus(ByVal D As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal N As Long)
    Dim i As Long, c As Long
    For i = 0 To N - 1
        c = MemLong(A + i * 4) - MemLong(B + i * 4) - c
        If c < 0 Then
            MemLong(D + i * 4) = c + 1073741824
            c = 1
        Else
            MemLong(D + i * 4) = c
            c = 0
        End If
    Next
End Sub

' D = A * M, M below 2^32
Private Sub BigTimes(ByVal D As LongLong, ByVal A As LongLong, ByVal N As Long, ByVal M As LongLong)
    Dim i As Long, c As LongLong
    For i = 0 To N - 1
        c = c + MemLong(A + i * 4) * M
        MemLong(D + i * 4) = c And 1073741823
        c = c \ 1073741824
    Next
End Sub

' D = A \ M, M below 2^32
Private Sub BigOver(ByVal D As LongLong, ByVal A As LongLong, ByVal N As Long, ByVal M As LongLong)
    Dim i As Long, c As LongLong, q As LongLong
    For i = N - 1 To 0 Step -1
        c = c * 1073741824^ + MemLong(A + i * 4)
        q = c \ M
        c = c - q * M
        MemLong(D + i * 4) = q
    Next
End Sub

' D = A * B, cut off. W: room for 2 * N limbs.
Private Sub BigMul(ByVal D As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal N As Long, ByVal W As LongLong)
    Dim i As Long, j As Long, c As LongLong, x As LongLong, p As LongLong
    BigZero W, 2 * N
    For i = 0 To N - 1
        x = MemLong(A + i * 4)
        If x <> 0 Then
            c = 0
            p = W + i * 4
            For j = 0 To N - 1
                c = c + x * MemLong(B + j * 4) + MemLong(p + j * 4)
                MemLong(p + j * 4) = c And 1073741823
                c = c \ 1073741824
            Next
            MemLong(p + N * 4) = c
        End If
    Next
    BigCopy D, W + (N - 1) * 4, N
End Sub

' D (N + 2 limbs) = A * V as whole numbers, V below 2^60.
Private Sub BigMulWhole(ByVal D As LongLong, ByVal A As LongLong, ByVal N As Long, ByVal V As LongLong)
    Dim i As Long, c As LongLong, x As LongLong, v0 As LongLong, v1 As LongLong
    v0 = V And 1073741823
    v1 = V \ 1073741824
    For i = 0 To N + 1
        x = 0
        If i < N Then x = MemLong(A + i * 4)
        c = c + x * v0
        If i > 0 And i <= N Then c = c + MemLong(A + (i - 1) * 4) * v1
        MemLong(D + i * 4) = c And 1073741823
        c = c \ 1073741824
    Next
End Sub

' The 30 bits from bit B up, of N limbs taken as a whole number.
Private Function BigBits(ByVal A As LongLong, ByVal N As Long, ByVal B As Long) As LongLong
    Dim k As Long, o As Long, r As LongLong
    If B <= -30 Then Exit Function
    k = (B + 30) \ 30 - 1
    o = B - k * 30
    If k >= N Then Exit Function
    If k >= 0 Then r = ShiftRight(MemLong(A + k * 4), o)
    If k + 1 < N Then r = r Or ShiftLeft(MemLong(A + (k + 1) * 4), 30 - o)
    BigBits = r And 1073741823
End Function

' The 62 bits from bit B up.
Private Function BigBits62(ByVal A As LongLong, ByVal N As Long, ByVal B As Long) As LongLong
    BigBits62 = BigBits(A, N, B) Or ShiftLeft(BigBits(A, N, B + 30), 30) Or ShiftLeft(BigBits(A, N, B + 60) And 3, 60)
End Function

' D (N limbs) = A (NA limbs) * 2^S, both as whole numbers.
Private Sub BigShift(ByVal D As LongLong, ByVal N As Long, ByVal A As LongLong, ByVal NA As Long, ByVal S As Long)
    Dim i As Long
    For i = 0 To N - 1
        MemLong(D + i * 4) = BigBits(A, NA, i * 30 - S)
    Next
End Sub

' D = F * 2^E, F below 2^60
Private Sub BigFromWhole(ByVal D As LongLong, ByVal N As Long, ByVal F As LongLong, ByVal E As Long)
    Dim w As LongLong
    w = MemAlloc(8)
    MemLong(w) = F And 1073741823
    MemLong(w + 4) = F \ 1073741824
    BigShift D, N, w, 2, E + 30 * (N - 1)
    MemFree w
End Sub

' The highest bit that is set.
Private Function BigTop(ByVal A As LongLong, ByVal N As Long) As Long
    Dim i As Long
    For i = N - 1 To 0 Step -1
        If MemLong(A + i * 4) <> 0 Then BigTop = i * 30 + BitLength(MemLong(A + i * 4)) - 1: Exit Function
    Next
End Function

' D = D + ln(P / Q), P >= Q, both below 2^17: 2 * (x + x^3 / 3 + x^5 / 5 ...), x = (P - Q) / (P + Q).
Private Sub BigAddLnRatio(ByVal D As LongLong, ByVal N As Long, ByVal P As LongLong, ByVal Q As LongLong)
    Dim t As LongLong, u As LongLong, k As Long
    If P = Q Then Exit Sub
    t = MemAlloc(N * 8)
    u = t + N * 4
    BigZero t, N
    MemLong(t + (N - 1) * 4) = 2
    BigTimes t, t, N, P - Q
    BigOver t, t, N, P + Q
    k = 1
    Do
        BigOver u, t, N, k
        If BigIsZero(u, N) Then Exit Do
        BigPlus D, u, N
        BigTimes t, t, N, P - Q
        BigOver t, t, N, P + Q
        BigTimes t, t, N, P - Q
        BigOver t, t, N, P + Q
        k = k + 2
    Loop
    MemFree t
End Sub

' D = e^(P / Q), P and Q below 2^13, the result below 2^30.
Private Sub BigExpRatio(ByVal D As LongLong, ByVal N As Long, ByVal P As LongLong, ByVal Q As LongLong)
    Dim t As LongLong, k As Long
    t = MemAlloc(N * 4)
    BigZero t, N
    BigZero D, N
    MemLong(t + (N - 1) * 4) = 1
    Do
        BigPlus D, t, N
        k = k + 1
        BigTimes t, t, N, P
        BigOver t, t, N, Q * k
    Loop Until BigIsZero(t, N)
    MemFree t
End Sub

' D (room for 6 * N limbs) = |ln(M * 2^(E - 52))|, less than 2^22 units off; Neg: below 0. As LnFast.
Private Sub BigLn(ByVal D As LongLong, ByVal N As Long, ByVal M As LongLong, ByVal E As Long, ByRef Neg As Boolean)
    Dim i As Long, j As Long, p As LongLong, q As LongLong, t As LongLong, z As LongLong, u As LongLong, w As LongLong, k As Long
    i = (M \ 70368744177664^) And 63
    p = (16384 + 63 + i) \ (64 + i)
    t = M * p
    j = (t - 1152921504606846976^) \ 281474976710656^
    q = (268435456 + 4095 + j) \ (4096 + j)
    z = D + N * 4
    u = D + N * 8
    w = D + N * 16
    ' z = t * q * 2^-76 - 1
    BigFromWhole z, N, t - 1152921504606846976^, -60
    MemLong(z + (N - 1) * 4) = 1
    BigTimes z, z, N, q
    BigOver z, z, N, 65536
    MemLong(z + (N - 1) * 4) = 0
    BigCopy D, z, N
    t = D + N * 12
    BigCopy t, z, N
    k = 1
    Do
        k = k + 1
        BigMul t, t, z, N, w
        BigOver u, t, N, k
        If BigIsZero(u, N) Then Exit Do
        If (k And 1) = 0 Then BigMinus D, D, u, N Else BigPlus D, u, N
    Loop
    BigAddLnRatio D, N, 256, p
    BigAddLnRatio D, N, 65536, q
    Neg = E < 0
    If E = 0 Then Exit Sub
    BigZero u, N
    BigAddLnRatio u, N, 2, 1
    BigTimes u, u, N, Abs(E)
    If Neg Then BigMinus D, u, D, N Else BigPlus D, u, N
End Sub

' e^(+-V) as the nearest Double R, V a big number at the start of W (room for 6 * N limbs) less than 2^(ErBits - 2)
' units off, ErBits at least 24 (k * ln 2 is less than 2^22 units off). False when that is not enough to choose.
Private Function BigExpRound(ByVal W As LongLong, ByVal N As Long, ByVal VNeg As Boolean, ByVal Neg As Boolean, ByVal ErBits As Long, _
    ByRef R As Double) As Boolean
    Dim k As Long, l As LongLong, u As LongLong, t As LongLong, m As LongLong, i As Long
    l = W + N * 4
    u = W + N * 8
    t = W + N * 12
    m = W + N * 16
    BigZero l, N
    BigAddLnRatio l, N, 2, 1
    ' V = k * ln 2 + the rest
    k = Int((MemLong(W + (N - 1) * 4) + MemLong(W + (N - 2) * 4) / 1073741824) * 1.4426950408889634)
    BigTimes u, l, N, k
    If BigLess(W, u, N) Then
        k = k - 1
        BigMinus u, u, l, N
    End If
    BigMinus W, W, u, N
    If Not BigLess(W, l, N) Then
        k = k + 1
        BigMinus W, W, l, N
    End If
    If VNeg Then
        k = -k
        If Not BigIsZero(W, N) Then
            k = k - 1
            BigMinus W, l, W, N
        End If
    End If
    ' u = 1 + W + W^2 / 2! + ...
    BigCopy u, W, N
    MemLong(u + (N - 1) * 4) = MemLong(u + (N - 1) * 4) + 1
    BigCopy t, W, N
    i = 1
    Do
        i = i + 1
        BigMul t, t, W, N, m
        BigOver t, t, N, i
        If BigIsZero(t, N) Then Exit Do
        BigPlus u, t, N
    Loop
    BigExpRound = BigRound(u, N, BigTop(u, N), 30 * (N - 1) - k, ErBits, Neg, R)
End Function

' The whole number A (N limbs, highest bit Top) * 2^-P as the nearest Double R, given that A is less than 2^ErBits
' off. False when that leaves two possible Doubles.
Private Function BigRound(ByVal A As LongLong, ByVal N As Long, ByVal Top As Long, ByVal P As Long, ByVal ErBits As Long, _
    ByVal Neg As Boolean, ByRef R As Double) As Boolean
    Dim u As LongLong, v As LongLong, lo As LongLong, hi As LongLong
    u = MemAlloc(N * 8)
    v = u + N * 4
    BigZero u, N
    MemLong(u + (ErBits \ 30) * 4) = ShiftLeft(1, ErBits Mod 30)
    BigMinus v, A, u, N
    lo = BigBits62(v, N, Top - 61)
    BigPlus A, u, N
    hi = BigBits62(A, N, Top - 61)
    MemFree u
    ' (past a power of two its highest bit is outside)
    If hi < lo Then Exit Function
    BigRound = RoundBetween(Neg, lo, hi, Top - 61 - P, R)
End Function

' ---------------------------------------------------------------- the tables

Private Function Tables() As LongLong
    Dim t As LongLong, old As LongLong
    t = AtomicAdd(MathTable, 0)
    If t = 0 Then
        t = MemAlloc(T_SIZE)
        TablesFill t
        old = AtomicCompareExchange(MathTable, t, 0)
        If old <> 0 Then MemFree t: t = old
    End If
    Tables = t
End Function

' A big number * 2^-Bits as a pair.
Private Sub TablePut(ByVal Address As LongLong, ByVal D As LongLong, ByVal Bits As Long)
    Dim b As Long
    b = 30 * (T_LIMBS - 1) - 124 + Bits
    MemLongLong(Address) = BigBits62(D, T_LIMBS, b + 62)
    MemLongLong(Address + 8) = BigBits62(D, T_LIMBS, b)
End Sub

Private Sub TablesFill(ByVal T As LongLong)
    Dim d As LongLong, i As Long, p As Long
    d = MemAlloc(T_LIMBS * 4)
    For i = 0 To 44
        BigExpRatio d, T_LIMBS, i, 64
        TablePut T + T_E1 + i * 16, d, 1
    Next
    For i = 0 To 63
        BigExpRatio d, T_LIMBS, i, 4096
        MemLong(d + (T_LIMBS - 1) * 4) = 0
        TablePut T + T_E2 + i * 16, d, 0
    Next
    For i = 0 To 63
        p = (16384 + 63 + i) \ (64 + i)
        MemLongLong(T + T_P + i * 8) = p
        BigZero d, T_LIMBS
        BigAddLnRatio d, T_LIMBS, 256, p
        TablePut T + T_L1 + i * 16, d, 0
    Next
    For i = 0 To 127
        p = (268435456 + 4095 + i) \ (4096 + i)
        MemLongLong(T + T_Q + i * 8) = p
        BigZero d, T_LIMBS
        BigAddLnRatio d, T_LIMBS, 65536, p
        TablePut T + T_L2 + i * 16, d, 0
    Next
    BigZero d, T_LIMBS
    BigAddLnRatio d, T_LIMBS, 2, 1
    TablePut T + T_LN2, d, 0
    p = 1
    For i = 2 To 10
        BigZero d, T_LIMBS
        MemLong(d + (T_LIMBS - 1) * 4) = 1
        BigOver d, d, T_LIMBS, i
        TablePut T + T_RN + i * 16, d, 0
        If i <= 8 Then
            p = p * i
            BigZero d, T_LIMBS
            MemLong(d + (T_LIMBS - 1) * 4) = 1
            BigOver d, d, T_LIMBS, p
            TablePut T + T_FN + i * 16, d, 0
        End If
    Next
    MemFree d
End Sub

' ---------------------------------------------------------------- Sin, Cos, Tan

' Which: 0 Sin, 1 Cos, 2 Tan.
Public Function MathCircle(ByVal X As Double, ByVal Which As Long) As Double
    Dim tb As LongLong, r1 As LongLong, r0 As LongLong, rx As Long, n As Long, flip As Boolean, neg As Boolean, r As Double
    Dim h As LongLong, l As LongLong, e As Long, h2 As LongLong, l2 As LongLong, e2 As Long, er As LongLong, er2 As LongLong
    If X >= 9.223372E+18 Or X <= -9.223372E+18 Then RaiseNumber 5
    If X < 7.450580596923828E-09 And X > -7.450580596923828E-09 Then
        ' below 2^-27 the first term decides
        If Which = 1 Then MathCircle = 1 Else MathCircle = X
        Exit Function
    End If
    If X <> X Then MathCircle = X: Exit Function
    tb = CircleTables()
    ' |X| = n * pi / 2 +- r, r = (r1, r0) * 2^(rx - 62) from 0 up to pi / 4
    n = Reduce(X, r1, r0, rx, flip)
    neg = X < 0
    If Which < 2 Then
        ' sin(n * pi / 2 + r) is sin r, cos r, -sin r, -cos r, and cos x = sin(x + pi / 2)
        If Which = 1 Then n = n + 1: neg = False
        If (n And 2) <> 0 Then neg = Not neg
        If (n And 1) = 0 Then
            If flip Then neg = Not neg
            SinQuick tb, r1, rx, h, e, er
            If RoundBetween(neg, h - er, h + er, e, r) Then MathCircle = r: Exit Function
            SinFull tb, r1, r0, rx, h, l, e
        Else
            CosQuick tb, r1, rx, h, e, er
            If RoundBetween(neg, h - er, h + er, e, r) Then MathCircle = r: Exit Function
            CosFull tb, r1, r0, rx, h, l, e
        End If
    Else
        ' tan(n * pi / 2 + r): tan r or -1 / tan r
        If flip Then neg = Not neg
        If (n And 1) <> 0 Then neg = Not neg
        SinCosQuick tb, r1, rx, h, e, er, h2, e2, er2
        If (n And 1) <> 0 Then Swap h, h2: Swap er, er2: SwapLong e, e2
        If er < 1048576 And er2 < 1048576 Then
            er = (er + er2) * 2 + 4
            e = e - e2 - 62
            If h >= h2 Then h = ShiftRight(h, 1): e = e + 1
            h = Divide62(h, h2)
            If RoundBetween(neg, h - er, h + er, e, r) Then MathCircle = r: Exit Function
        End If
        SinFull tb, r1, r0, rx, h, l, e
        CosFull tb, r1, r0, rx, h2, l2, e2
        If (n And 1) <> 0 Then Swap h, h2: Swap l, l2: SwapLong e, e2
        e = e - e2 - 62
        If h >= h2 Then
            l = ShiftRight(l, 1) Or ShiftLeft(h And 1, 61)
            h = ShiftRight(h, 1)
            e = e + 1
        End If
        DividePair h, l, h2, l2, h, l
    End If
    RoundBetween neg, h, h, e, r
    MathCircle = r
End Function

Private Sub Swap(ByRef A As LongLong, ByRef B As LongLong)
    Dim t As LongLong
    t = A
    A = B
    B = t
End Sub

Private Sub SwapLong(ByRef A As Long, ByRef B As Long)
    Dim t As Long
    t = A
    A = B
    B = t
End Sub

' |X| = n * pi / 2 + r, or - r when Flip is set: r = (R1, R0) * 2^(RX - 62), R1 at least 2^61, from 0 up to pi / 4.
' The result is n Mod 4. |X| is from 2^-27 up to 2^63.
Private Function Reduce(ByVal X As Double, ByRef R1 As LongLong, ByRef R0 As LongLong, ByRef RX As Long, ByRef Flip As Boolean) As Long
    Dim f As LongLong, e As Long, t As LongLong, p0 As LongLong, p1 As LongLong, p2 As LongLong, p3 As LongLong, p4 As LongLong
    Dim b As Long, h As LongLong, l As LongLong
    Parts X, f, e
    Flip = False
    If X < 0.785398163397448 And X > -0.785398163397448 Then
        R1 = f * 512
        R0 = 0
        RX = e - 9
        Exit Function
    End If
    ' f * 2 / pi = p0 + (p1, p2, p3, p4) of 1
    t = MulLow(f, TP4) + MulHigh(f, TP5)
    p4 = t And M62
    t = MulLow(f, TP3) + MulHigh(f, TP4) + ShiftRight(t, 62)
    p3 = t And M62
    t = MulLow(f, TP2) + MulHigh(f, TP3) + ShiftRight(t, 62)
    p2 = t And M62
    t = MulLow(f, TP1) + MulHigh(f, TP2) + ShiftRight(t, 62)
    p1 = t And M62
    p0 = MulHigh(f, TP1) + ShiftRight(t, 62)
    ' times 2^e, e from -53 to 10: the whole part mod 4 and 186 bits of the rest
    If e >= 0 Then
        p0 = ShiftLeft(p0, e) Or ShiftRight(p1, 62 - e)
        p1 = ShiftLeft(p1, e) Or ShiftRight(p2, 62 - e)
        p2 = ShiftLeft(p2, e) Or ShiftRight(p3, 62 - e)
        p3 = ShiftLeft(p3, e) Or ShiftRight(p4, 62 - e)
    Else
        e = -e
        p3 = ShiftLeft(p2, 62 - e) Or ShiftRight(p3, e)
        p2 = ShiftLeft(p1, 62 - e) Or ShiftRight(p2, e)
        p1 = ShiftLeft(p0, 62 - e) Or ShiftRight(p1, e)
        p0 = ShiftRight(p0, e)
    End If
    If p1 >= 2305843009213693952^ Then
        ' nearer to the next one: 1 - the rest
        p0 = p0 + 1
        Flip = True
        p1 = M62 - p1
        p2 = M62 - p2
        p3 = M62 - p3
    End If
    Reduce = p0 And 3
    e = 0
    If p1 = 0 Then
        p1 = p2
        p2 = p3
        p3 = 0
        e = -62
    End If
    b = BitLength(p1)
    p1 = ShiftLeft(p1, 62 - b) Or ShiftRight(p2, b)
    p2 = ShiftLeft(p2, 62 - b) Or ShiftRight(p3, b)
    ' times pi / 2
    MulPair p1, p2, QP1, QP0, h, l
    RX = e + b - 124 + 1 + Normalize(0, h, l, R1, R0) + 62
End Function

' sin(R1 * 2^RX) as H * 2^E, H at least 2^61 and less than Er off (worked out: at most 3.3 units before the shift, the
' cosine 4.3).
Private Sub SinQuick(ByVal Tb As LongLong, ByVal R1 As LongLong, ByVal RX As Long, ByRef H As LongLong, ByRef E As Long, ByRef Er As LongLong)
    Dim w As LongLong, z As LongLong, i As Long, s As LongLong, b As Long
    w = 0
    If RX > -125 Then w = ShiftRight(R1, -62 - RX)
    i = ShiftRight(w, 56)
    If i = 0 Then
        ' r - r * (r^2 / 3! - r^4 / 5! + r^6 / 7!), exact to its own last bits
        H = R1 - MulHigh(R1, SineRest(Tb, MulHigh(w, w)))
        E = RX
        Er = 5
        If H < 2305843009213693952^ Then H = H * 2: E = E - 1: Er = 10
        Exit Sub
    End If
    w = w And 72057594037927935^
    z = MulHigh(w, w)
    s = MemLongLong(Tb + C_SIN + i * 8)
    s = s - MulHigh(s, CosineRest(Tb, z)) + MulHigh(MemLongLong(Tb + C_COS + i * 8), w - MulHigh(w, SineRest(Tb, z)))
    b = BitLength(s)
    H = ShiftLeft(s, 62 - b)
    E = b - 124
    Er = ShiftLeft(5, 62 - b)
End Sub

' The same for the cosine.
Private Sub CosQuick(ByVal Tb As LongLong, ByVal R1 As LongLong, ByVal RX As Long, ByRef H As LongLong, ByRef E As Long, ByRef Er As LongLong)
    Dim w As LongLong, z As LongLong, i As Long, c As LongLong
    If RX > -125 Then w = ShiftRight(R1, -62 - RX)
    i = ShiftRight(w, 56)
    w = w And 72057594037927935^
    z = MulHigh(w, w)
    c = MemLongLong(Tb + C_COS + i * 8)
    H = c - MulHigh(c, CosineRest(Tb, z)) - MulHigh(MemLongLong(Tb + C_SIN + i * 8), w - MulHigh(w, SineRest(Tb, z)))
    E = -62
    Er = 5
End Sub

' Both at once.
Private Sub SinCosQuick(ByVal Tb As LongLong, ByVal R1 As LongLong, ByVal RX As Long, ByRef H As LongLong, ByRef E As Long, ByRef Er As LongLong, _
    ByRef H2 As LongLong, ByRef E2 As Long, ByRef Er2 As LongLong)
    Dim w As LongLong, z As LongLong, i As Long, s As LongLong, c As LongLong, sw As LongLong, cw As LongLong, b As Long
    If RX > -125 Then w = ShiftRight(R1, -62 - RX)
    i = ShiftRight(w, 56)
    w = w And 72057594037927935^
    z = MulHigh(w, w)
    sw = SineRest(Tb, z)
    cw = CosineRest(Tb, z)
    s = MemLongLong(Tb + C_SIN + i * 8)
    c = MemLongLong(Tb + C_COS + i * 8)
    If i = 0 Then
        H = R1 - MulHigh(R1, sw)
        E = RX
        Er = 5
        If H < 2305843009213693952^ Then H = H * 2: E = E - 1: Er = 10
    End If
    w = w - MulHigh(w, sw)
    H2 = c - MulHigh(c, cw) - MulHigh(s, w)
    E2 = -62
    Er2 = 5
    If i > 0 Then
        s = s - MulHigh(s, cw) + MulHigh(c, w)
        b = BitLength(s)
        H = ShiftLeft(s, 62 - b)
        E = b - 124
        Er = ShiftLeft(5, 62 - b)
    End If
End Sub

' 1 - sin(w) / w for z = w^2, w below 2^-6
Private Function SineRest(ByVal Tb As LongLong, ByVal Z As LongLong) As LongLong
    SineRest = MulHigh(Z, MemLongLong(Tb + C_FN + 48) - MulHigh(Z, MemLongLong(Tb + C_FN + 80) - MulHigh(Z, MemLongLong(Tb + C_FN + 112))))
End Function

' 1 - cos(w)
Private Function CosineRest(ByVal Tb As LongLong, ByVal Z As LongLong) As LongLong
    CosineRest = MulHigh(Z, MemLongLong(Tb + C_FN + 32) - MulHigh(Z, MemLongLong(Tb + C_FN + 64) - MulHigh(Z, MemLongLong(Tb + C_FN + 96) - _
        MulHigh(Z, MemLongLong(Tb + C_FN + 128)))))
End Function

' sin((R1, R0) * 2^(RX - 62)) as (H, L) * 2^(E - 62), H at least 2^61: r * (1 - r^2 / 3! + r^4 / 5! ... - r^30 / 31!)
Private Sub SinFull(ByVal Tb As LongLong, ByVal R1 As LongLong, ByVal R0 As LongLong, ByVal RX As Long, _
    ByRef H As LongLong, ByRef L As LongLong, ByRef E As Long)
    Dim z1 As LongLong, z0 As LongLong, q1 As LongLong, q0 As LongLong
    ToFixed R1, R0, RX, z1, z0
    MulPair z1, z0, z1, z0, z1, z0
    Series Tb + C_FN, 31, 3, z1, z0, q1, q0
    MulPair R1, R0, q1, q0, z1, z0
    E = RX + 62 + Normalize(0, z1, z0, H, L)
End Sub

' The same for the cosine: 1 - r^2 / 2! + r^4 / 4! ... - r^30 / 30!
Private Sub CosFull(ByVal Tb As LongLong, ByVal R1 As LongLong, ByVal R0 As LongLong, ByVal RX As Long, _
    ByRef H As LongLong, ByRef L As LongLong, ByRef E As Long)
    Dim z1 As LongLong, z0 As LongLong
    ToFixed R1, R0, RX, z1, z0
    MulPair z1, z0, z1, z0, z1, z0
    Series Tb + C_FN, 30, 2, z1, z0, H, L
    E = -62
End Sub

' (Q1, Q0) = 1 - Z * (t(First) - Z * (t(First + 2) ... - Z * t(Last))), t(n) the pairs at Terms. 1 itself becomes the
' largest pair.
Private Sub Series(ByVal Terms As LongLong, ByVal Last As Long, ByVal First As Long, ByVal Z1 As LongLong, ByVal Z0 As LongLong, _
    ByRef Q1 As LongLong, ByRef Q0 As LongLong)
    Dim n As Long, p1 As LongLong, p0 As LongLong
    p1 = MemLongLong(Terms + Last * 16)
    p0 = MemLongLong(Terms + Last * 16 + 8)
    For n = Last - 2 To First Step -2
        MulPair Z1, Z0, p1, p0, p1, p0
        SubFrom p1, p0, MemLongLong(Terms + n * 16), MemLongLong(Terms + n * 16 + 8)
    Next
    MulPair Z1, Z0, p1, p0, p1, p0
    Q1 = M62 - p1
    Q0 = M62 - p0
End Sub

' (R1, R0) * 2^(RX - 62), below 1, as the pair (F1, F0) of 1.
Private Sub ToFixed(ByVal R1 As LongLong, ByVal R0 As LongLong, ByVal RX As Long, ByRef F1 As LongLong, ByRef F0 As LongLong)
    Dim s As Long
    s = -62 - RX
    F1 = 0
    F0 = 0
    If s < 62 Then
        F1 = ShiftRight(R1, s)
        F0 = ShiftRight(R0, s) Or ShiftLeft(R1, 62 - s)
    ElseIf s < 124 Then
        F0 = ShiftRight(R1, s - 62)
    End If
End Sub

' ---------------------------------------------------------------- dividing

' N * 2^62 \ D, for N < D and D from 2^61 up to 2^62.
Private Function Divide62(ByVal N As LongLong, ByVal D As LongLong) As LongLong
    Dim dh As LongLong, dl As LongLong, h As LongLong, i As Long, q As LongLong
    ' 31 bits at a time: h is at most 2 too large at first
    dh = ShiftRight(D, 31)
    dl = D And 2147483647
    For i = 1 To 2
        h = N \ dh
        N = (N - h * dh) * 2147483648^ - h * dl
        Do While N < 0
            h = h - 1
            N = N + D
        Loop
        q = q * 2147483648^ + h
    Next
    Divide62 = q
End Function

' (Q1, Q0) = (N1, N0) / (D1, D0) of 1, for N < D and D1 at least 2^61; a few units of 2^-124 too small.
Private Sub DividePair(ByVal N1 As LongLong, ByVal N0 As LongLong, ByVal D1 As LongLong, ByVal D0 As LongLong, _
    ByRef Q1 As LongLong, ByRef Q0 As LongLong)
    Dim y As LongLong, a1 As LongLong, a0 As LongLong, r1 As LongLong, r0 As LongLong
    ' y: half of 1 / D, just below it
    y = Divide62(2305843009213693952^, D1 + 1)
    MulPair N1, N0, y, 0, a1, a0
    AddPair a1, a0, a1, a0
    ' the rest, about 2^-60 of N, once more
    MulPair a1, a0, D1, D0, r1, r0
    SubFrom r1, r0, N1, N0
    MulPair r1, r0, y, 0, r1, r0
    AddPair r1, r0, r1, r0
    AddPair a1, a0, r1, r0
    Q1 = a1
    Q0 = a0
End Sub

' ---------------------------------------------------------------- Atn

Public Function MathAtn(ByVal X As Double) As Double
    Dim tb As LongLong, a As Double, f As LongLong, e As Long, neg As Boolean, r As Double, i As Long, b As Long, k As Long
    Dim n1 As LongLong, n0 As LongLong, n2 As LongLong, d1 As LongLong, d0 As LongLong, u As LongLong, z As LongLong, h As LongLong, er As LongLong
    Dim u1 As LongLong, u0 As LongLong, z1 As LongLong, z0 As LongLong, l As LongLong
    neg = X < 0
    a = X
    If neg Then a = -a
    If X <> X Or a < 7.450580596923828E-09 Then MathAtn = X: Exit Function
    If a > 1E+19 Then
        MathAtn = 1.5707963267948966
        If neg Then MathAtn = -1.5707963267948966
        Exit Function
    End If
    tb = CircleTables()
    Parts a, f, e
    If a < 0.015625 Then
        ' a - a * (a^2 / 3 - a^4 / 5 + ...)
        f = f * 512
        e = e - 9
        u = ShiftRight(f, -62 - e)
        h = f - MulHigh(f, AtnRest(tb, MulHigh(u, u)))
        k = e
        er = 8
        If h < 2305843009213693952^ Then h = h * 2: k = k - 1: er = 16
        If RoundBetween(neg, h - er, h + er, k, r) Then MathAtn = r: Exit Function
        ToFixed f, 0, e, u1, u0
        MulPair u1, u0, u1, u0, z1, z0
        Series tb + C_RN, 21, 3, z1, z0, u1, u0
        MulPair f, 0, u1, u0, z1, z0
        k = e + 62 + Normalize(0, z1, z0, h, l)
        RoundBetween neg, h, h, k, r
        MathAtn = r
        Exit Function
    End If
    If a = 1 Then
        MathAtn = 0.78539816339744828
        If neg Then MathAtn = -0.78539816339744828
        Exit Function
    End If
    ' atn a = atn(i / 64) + atn u, or pi / 2 - atn(i / 64) - atn u for a above 1, with u = n / d below 2^-6
    If a < 1 Then
        ' u = (a - i / 64) / (1 + i * a / 64), both halved
        i = Int(a * 64)
        WholePair f, e, n2, n1, n0
        n1 = n1 - i * 72057594037927936^
        n0 = ShiftRight(n0, 1) Or ShiftLeft(n1 And 1, 61)
        n1 = ShiftRight(n1, 1)
        WholePair f * i, e - 6, n2, d1, d0
        d1 = d1 + B62
        d0 = ShiftRight(d0, 1) Or ShiftLeft(d1 And 1, 61)
        d1 = ShiftRight(d1, 1)
    Else
        ' u = (1 - i * a / 64) / (a + i / 64), both times 2^-k
        i = Int(64 / a)
        k = e + 54
        WholePair f, e - k, n2, d1, d0
        n1 = M62
        n0 = M62
        If i > 0 Then
            WholePair f * i, e - 6, n2, n1, n0
            If n2 > 0 Then i = i - 1: WholePair f * i, e - 6, n2, n1, n0      ' (64 / a was rounded up)
            n1 = M62 - n1
            n0 = M62 - n0
            d1 = d1 + ShiftRight(i * 72057594037927936^, k)
        End If
        b = 62 - BitLength(d1)
        If b > 0 Then
            d1 = ShiftLeft(d1, b) Or ShiftRight(d0, 62 - b)
            d0 = ShiftLeft(d0, b)
            k = k - b
        End If
        If k >= 62 Then
            n0 = ShiftRight(n1, k - 62)
            n1 = 0
        Else
            n0 = ShiftRight(n0, k) Or ShiftLeft(n1, 62 - k)
            n1 = ShiftRight(n1, k)
        End If
    End If
    ' in 62 bits
    u = Divide62(n1, d1)
    z = MulHigh(u, u)
    h = MemLongLong(tb + C_ATN + i * 16) + u - MulHigh(u, AtnRest(tb, z))
    If a > 1 Then h = B62 - h + HP1
    If h >= B62 Then
        h = ShiftRight(h, 1)
        k = -61
        er = 8
    Else
        b = 62 - BitLength(h)
        h = ShiftLeft(h, b)
        k = -62 - b
        er = ShiftLeft(8, b)
    End If
    If RoundBetween(neg, h - er, h + er, k, r) Then MathAtn = r: Exit Function
    ' and in 124
    DividePair n1, n0, d1, d0, u1, u0
    MulPair u1, u0, u1, u0, z1, z0
    Series tb + C_RN, 21, 3, z1, z0, h, l
    MulPair u1, u0, h, l, u1, u0
    AddPair u1, u0, MemLongLong(tb + C_ATN + i * 16), MemLongLong(tb + C_ATN + i * 16 + 8)
    n2 = 0
    If a > 1 Then
        SubFrom u1, u0, B62 + HP1, HP0
        If u1 >= B62 Then u1 = u1 - B62: n2 = 1
    End If
    k = Normalize(n2, u1, u0, h, l)
    RoundBetween neg, h, h, k, r
    MathAtn = r
End Function

' 1 - atn(u) / u for z = u^2, u below 2^-6
Private Function AtnRest(ByVal Tb As LongLong, ByVal Z As LongLong) As LongLong
    AtnRest = MulHigh(Z, MemLongLong(Tb + C_RN + 48) - MulHigh(Z, MemLongLong(Tb + C_RN + 80) - MulHigh(Z, MemLongLong(Tb + C_RN + 112) - _
        MulHigh(Z, MemLongLong(Tb + C_RN + 144)))))
End Function

' F * 2^E (F below 2^62, E at least -124) as V2 + (V1, V0) of 1, below 2^60.
Private Sub WholePair(ByVal F As LongLong, ByVal E As Long, ByRef V2 As LongLong, ByRef V1 As LongLong, ByRef V0 As LongLong)
    E = E + 124
    If E < 62 Then
        V2 = 0
        V1 = 0
        If E > 0 Then V1 = ShiftRight(F, 62 - E)
        V0 = ShiftLeft(F, E)
    Else
        V2 = ShiftRight(F, 124 - E)
        V1 = ShiftLeft(F, E - 62)
        V0 = 0
    End If
End Sub

' ---------------------------------------------------------------- the table

Private Function CircleTables() As LongLong
    Dim t As LongLong, old As LongLong
    t = AtomicAdd(CircleTable, 0)
    If t = 0 Then
        t = MemAlloc(C_SIZE)
        CircleFill t
        old = AtomicCompareExchange(CircleTable, t, 0)
        If old <> 0 Then MemFree t: t = old
    End If
    CircleTables = t
End Function

Private Sub CircleFill(ByVal T As LongLong)
    Dim d As LongLong, u As LongLong, w As LongLong, i As Long, k As Long, one As Long
    d = MemAlloc(T_LIMBS * 12)
    u = d + T_LIMBS * 4
    w = d + T_LIMBS * 8
    one = (T_LIMBS - 1) * 4
    For i = 0 To 50
        ' d = 1 - x^2 / 2! + x^4 / 4! ..., w = x - x^3 / 3! + ...
        BigZero d, T_LIMBS
        BigZero u, T_LIMBS
        BigZero w, T_LIMBS
        MemLong(d + one) = 1
        MemLong(u + one) = 1
        k = 0
        Do
            k = k + 1
            BigTimes u, u, T_LIMBS, i
            BigOver u, u, T_LIMBS, 64 * k
            If BigIsZero(u, T_LIMBS) Then Exit Do
            Select Case k And 3
            Case 1: BigPlus w, u, T_LIMBS
            Case 2: BigMinus d, d, u, T_LIMBS
            Case 3: BigMinus w, w, u, T_LIMBS
            Case Else: BigPlus d, u, T_LIMBS
            End Select
        Loop
        MemLongLong(T + C_SIN + i * 8) = BigBits62(w, T_LIMBS, 30 * (T_LIMBS - 1) - 62)
        If i = 0 Then
            MemLongLong(T + C_COS) = B62
        Else
            MemLongLong(T + C_COS + i * 8) = BigBits62(d, T_LIMBS, 30 * (T_LIMBS - 1) - 62)
        End If
    Next
    ' atn(i / 64) - atn((i - 1) / 64) = atn(64 / (4096 + i * (i - 1)))
    BigZero d, T_LIMBS
    TablePut T + C_ATN, d, 0
    For i = 1 To 63
        BigZero u, T_LIMBS
        MemLong(u + one) = 1
        BigTimes u, u, T_LIMBS, 64
        BigOver u, u, T_LIMBS, 4096 + i * (i - 1)
        k = 1
        Do
            BigOver w, u, T_LIMBS, k
            If BigIsZero(w, T_LIMBS) Then Exit Do
            If (k And 2) = 0 Then BigPlus d, w, T_LIMBS Else BigMinus d, d, w, T_LIMBS
            BigTimes u, u, T_LIMBS, 4096
            BigOver u, u, T_LIMBS, 4096 + i * (i - 1)
            BigOver u, u, T_LIMBS, 4096 + i * (i - 1)
            k = k + 2
        Loop
        TablePut T + C_ATN + i * 16, d, 0
    Next
    BigZero d, T_LIMBS
    MemLong(d + one) = 1
    For i = 2 To 31
        BigOver d, d, T_LIMBS, i
        TablePut T + C_FN + i * 16, d, 0
        If i <= 21 Then
            BigZero u, T_LIMBS
            MemLong(u + one) = 1
            BigOver u, u, T_LIMBS, i
            TablePut T + C_RN + i * 16, u, 0
        End If
    Next
    MemFree d
End Sub
