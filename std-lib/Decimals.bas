Attribute VB_Name = "Decimals"
' Decimals (vb6-lang/11-numbers.md "Decimal conversions and arithmetic"; compiler/DESIGN.md "Decimal"): a whole number
' below 2^96 without its sign, divided by 10^Scale (0 to 28). Every result is the exact one, rounded once, half to even.
' In memory, 16 bytes as in a Variant: +0 the type word (0 in a Decimal variable), +2 the scale, +3 the sign (128:
' negative), +4 the upper 32 bits of the number, +8 the lower 64.
'
' Numbers are worked out in limbs of 31 bits, a LongLong each, lowest first; P is the address of the first, N how many
' are in use (those above are 0). As in MathCore, the compiler leaves out the tests for overflow here: limbs have room by design.
Option Explicit

Private Const M31 As LongLong = 2147483647^
Private Const B31 As LongLong = 2147483648^
Private Const B62 As LongLong = 4611686018427387904^
Private Const P9 As LongLong = 1000000000^
Private Const MINLL As LongLong = -9223372036854775807^ - 1

' Room for 12 limbs.
Private Type Limbs
    A0 As LongLong
    A1 As LongLong
    A2 As LongLong
    A3 As LongLong
    A4 As LongLong
    A5 As LongLong
    A6 As LongLong
    A7 As LongLong
    A8 As LongLong
    A9 As LongLong
    A10 As LongLong
    A11 As LongLong
End Type

' Room for the program's Err (Runtime.ErrSave).
Private Type ErrRoom
    A0 As LongLong
    A1 As LongLong
    A2 As LongLong
    A3 As LongLong
    A4 As LongLong
    A5 As LongLong
End Type

' ---------------------------------------------------------------- limbs

' 10^K, K from 0 to 18.
Private Function Ten(ByVal K As Long) As LongLong
    Select Case K
    Case 0: Ten = 1
    Case 1: Ten = 10
    Case 2: Ten = 100
    Case 3: Ten = 1000
    Case 4: Ten = 10000
    Case 5: Ten = 100000
    Case 6: Ten = 1000000
    Case 7: Ten = 10000000
    Case 8: Ten = 100000000
    Case 9: Ten = 1000000000
    Case 10: Ten = 10000000000^
    Case 11: Ten = 100000000000^
    Case 12: Ten = 1000000000000^
    Case 13: Ten = 10000000000000^
    Case 14: Ten = 100000000000000^
    Case 15: Ten = 1000000000000000^
    Case 16: Ten = 10000000000000000^
    Case 17: Ten = 100000000000000000^
    Case Else: Ten = 1000000000000000000^
    End Select
End Function

' The number of the Decimal at D in 4 limbs.
Private Sub LimbsOf(ByVal D As LongLong, ByVal P As LongLong)
    Dim lo As LongLong, hi As LongLong
    lo = MemLongLong(D + 8)
    hi = ShiftRight(MemLongLong(D), 32)
    MemLongLong(P) = lo And M31
    MemLongLong(P + 8) = ShiftRight(lo, 31) And M31
    MemLongLong(P + 16) = ShiftRight(lo, 62) + (hi And 536870911) * 4
    MemLongLong(P + 24) = ShiftRight(hi, 29)
End Sub

' The 4 limbs at P (below 2^96) as a Decimal; 0 has no sign.
Private Function Made(ByVal P As LongLong, ByVal Scl As Long, ByVal Neg As Boolean) As Decimal
    Dim r As Decimal, lo As LongLong, hi As LongLong, w As LongLong
    lo = MemLongLong(P) + MemLongLong(P + 8) * B31 + (MemLongLong(P + 16) And 3) * 4611686018427387904^
    hi = ShiftRight(MemLongLong(P + 16), 2) + MemLongLong(P + 24) * 536870912
    w = Scl * 65536
    If Neg Then If lo <> 0 Or hi <> 0 Then w = w + B31
    MemLongLong(VarPtr(r)) = w + hi * 4294967296^
    MemLongLong(VarPtr(r) + 8) = lo
    Made = r
End Function

' V / 10^Scl as a Decimal (V is not the smallest LongLong).
Private Function Small(ByVal V As LongLong, ByVal Scl As Long) As Decimal
    Dim r As Decimal, w As LongLong
    w = Scl * 65536
    If V < 0 Then V = -V: w = w + B31
    MemLongLong(VarPtr(r)) = w
    MemLongLong(VarPtr(r) + 8) = V
    Small = r
End Function

Private Function BitCount(ByVal P As LongLong, ByVal N As Long) As Long
    Dim i As Long
    For i = N - 1 To 0 Step -1
        If MemLongLong(P + i * 8) <> 0 Then BitCount = i * 31 + BitLength(MemLongLong(P + i * 8)): Exit Function
    Next
End Function

' N without the limbs at the top that are 0.
Private Function Used(ByVal P As LongLong, ByVal N As Long) As Long
    Do While N > 0
        If MemLongLong(P + N * 8 - 8) <> 0 Then Exit Do
        N = N - 1
    Loop
    Used = N
End Function

' P = P * F + C (F and C below 2^31).
Private Sub TimesSmall(ByVal P As LongLong, ByRef N As Long, ByVal F As LongLong, ByVal C As LongLong)
    Dim i As Long
    For i = 0 To N - 1
        C = C + MemLongLong(P + i * 8) * F
        MemLongLong(P + i * 8) = C And M31
        C = ShiftRight(C, 31)
    Next
    If C > 0 Then MemLongLong(P + N * 8) = C: N = N + 1
End Sub

Private Sub TimesTen(ByVal P As LongLong, ByRef N As Long, ByVal K As Long)
    Do While K >= 9
        TimesSmall P, N, P9, 0
        K = K - 9
    Loop
    If K > 0 Then TimesSmall P, N, Ten(K), 0
End Sub

' P = P \ D (D below 2^31); gives the remainder. One division gives 2^62 / D; a product with it is a quotient or one less.
Private Function OverSmall(ByVal P As LongLong, ByVal N As Long, ByVal D As LongLong) As LongLong
    Dim i As Long, r As LongLong, q As LongLong, inv As LongLong
    inv = B62 \ D
    For i = N - 1 To 0 Step -1
        r = r * B31 + MemLongLong(P + i * 8)
        q = MulHigh(r, inv)
        r = r - q * D
        If r >= D Then q = q + 1: r = r - D
        MemLongLong(P + i * 8) = q
    Next
    OverSmall = r
End Function

' The same for 10^9 and 10, which the processor need not divide by: the compiler multiplies instead.
Private Function OverBillion(ByVal P As LongLong, ByVal N As Long) As LongLong
    Dim i As Long, r As LongLong, q As LongLong
    For i = N - 1 To 0 Step -1
        r = r * B31 + MemLongLong(P + i * 8)
        q = r \ 1000000000^
        MemLongLong(P + i * 8) = q
        r = r - q * 1000000000^
    Next
    OverBillion = r
End Function

Private Function OverTen(ByVal P As LongLong, ByVal N As Long) As LongLong
    Dim i As Long, r As LongLong, q As LongLong
    For i = N - 1 To 0 Step -1
        r = r * B31 + MemLongLong(P + i * 8)
        q = r \ 10
        MemLongLong(P + i * 8) = q
        r = r - q * 10
    Next
    OverTen = r
End Function

' P = P + 1.
Private Sub PlusOne(ByVal P As LongLong)
    Dim i As Long, d As LongLong
    Do
        d = MemLongLong(P + i) + 1
        If d <= M31 Then Exit Do
        MemLongLong(P + i) = 0
        i = i + 8
    Loop
    MemLongLong(P + i) = d
End Sub

' Drops the last K digits of P. Mode 0: rounds half to even, 1: a half away from zero, 2: cuts off, 3: any rest counts
' as one more. Rest: something not 0 was left out below the last digit.
Private Sub DropDigits(ByVal P As LongLong, ByVal N As Long, ByVal K As Long, ByVal Rest As Boolean, ByVal Mode As Long)
    Dim d As LongLong, up As Boolean
    If K <= 0 Then Exit Sub
    K = K - 1
    Do While K >= 9
        If OverBillion(P, N) <> 0 Then Rest = True
        If N > 0 Then N = N - 1 - (MemLongLong(P + N * 8 - 8) <> 0)
        K = K - 9
    Loop
    If K > 0 Then If OverSmall(P, N, Ten(K)) <> 0 Then Rest = True
    d = OverTen(P, N)
    Select Case Mode
    Case 0
        If d > 5 Then
            up = True
        ElseIf d = 5 Then
            up = Rest Or (MemLongLong(P) And 1) <> 0
        End If
    Case 1: up = d >= 5
    Case 3: up = d <> 0 Or Rest
    End Select
    If up Then PlusOne P
End Sub

' P / 10^Scl as a Decimal: rounded once to as many digits as fit; error 6 when it is too large. Rest: something below
' the last digit was left out (P then has more digits than fit). P is changed.
Private Function Fit(ByVal P As LongLong, ByVal N As Long, ByVal Scl As Long, ByVal Neg As Boolean, ByVal Rest As Boolean) As Decimal
    Dim bits As Long, k As Long, z As Decimal, d As LongLong, j As Long, up As Boolean
    N = Used(P, N)
    bits = BitCount(P, N)
    ' at least K digits must go
    If bits > 96 Then k = ((bits - 97) * 30102 + 99999) \ 100000
    If Scl - k > 28 Then k = Scl - 28
    If k = 0 And bits <= 96 Then Fit = Made(P, Scl, Neg): Exit Function
    If k > 120 Then Fit = z: Exit Function
    If k > 0 Then
        j = k - 1
        Do While j >= 9
            If OverBillion(P, N) <> 0 Then Rest = True
            j = j - 9
        Loop
        If j > 0 Then If OverSmall(P, N, Ten(j)) <> 0 Then Rest = True
        d = OverTen(P, N)
    End If
    ' D is the digit after the last one; P is still cut off, not rounded
    Do
        If BitCount(P, N) <= 96 Then
            up = d > 5
            If d = 5 Then up = Rest Or (MemLongLong(P) And 1) <> 0
            If Not up Then Exit Do
            ' (2^96 - 1 has no room for one more)
            If MemLongLong(P + 24) <> 7 Or (MemLongLong(P) And MemLongLong(P + 8) And MemLongLong(P + 16)) <> M31 Then PlusOne P: Exit Do
        End If
        If d <> 0 Then Rest = True
        k = k + 1
        d = OverTen(P, N)
    Loop
    If k > Scl Then RaiseNumber 6
    Fit = Made(P, Scl - k, Neg)
End Function

' -1, 0 or 1.
Private Function LimbsCompared(ByVal A As LongLong, ByVal B As LongLong, ByVal N As Long) As Long
    Dim i As Long, x As LongLong, y As LongLong
    For i = N - 1 To 0 Step -1
        x = MemLongLong(A + i * 8)
        y = MemLongLong(B + i * 8)
        If x <> y Then
            If x > y Then LimbsCompared = 1 Else LimbsCompared = -1
            Exit Function
        End If
    Next
End Function

' ---------------------------------------------------------------- + - * / and comparing

' Two Decimals at A and B with numbers below 2^62 that fit the same scale: X and Y get them, with their signs.
Private Function BothSmall(ByVal A As LongLong, ByVal B As LongLong, ByRef X As LongLong, ByRef Y As LongLong, ByRef Scl As Long) As Boolean
    Dim wa As LongLong, wb As LongLong, k As Long, t As LongLong
    wa = MemLongLong(A)
    wb = MemLongLong(B)
    If ShiftRight(wa Or wb, 32) <> 0 Then Exit Function
    X = MemLongLong(A + 8)
    Y = MemLongLong(B + 8)
    If BitLength(X Or Y) > 62 Then Exit Function
    Scl = ShiftRight(wa, 16) And 255
    k = (ShiftRight(wb, 16) And 255) - Scl
    If k > 0 Then
        If k > 18 Then Exit Function
        t = Ten(k)
        If BitLength(X) + BitLength(t) > 62 Then Exit Function
        X = X * t
        Scl = Scl + k
    ElseIf k < 0 Then
        If k < -18 Then Exit Function
        t = Ten(-k)
        If BitLength(Y) + BitLength(t) > 62 Then Exit Function
        Y = Y * t
    End If
    If (wa And B31) <> 0 Then X = -X
    If (wb And B31) <> 0 Then Y = -Y
    BothSmall = True
End Function

' The numbers of the Decimals at A and B in 8 limbs with the same scale, which it gives.
Private Function SameScale(ByVal A As LongLong, ByVal B As LongLong, ByVal X As LongLong, ByVal Y As LongLong) As Long
    Dim sa As Long, sb As Long, n As Long
    LimbsOf A, X
    LimbsOf B, Y
    sa = MemByte(A + 2)
    sb = MemByte(B + 2)
    If sa < sb Then
        n = Used(X, 4)
        TimesTen X, n, sb - sa
        sa = sb
    ElseIf sb < sa Then
        n = Used(Y, 4)
        TimesTen Y, n, sa - sb
    End If
    SameScale = sa
End Function

Public Function DecAdd(ByVal A As Decimal, ByVal B As Decimal) As Decimal
    Dim u As LongLong, v As LongLong, s As Long
    If BothSmall(VarPtr(A), VarPtr(B), u, v, s) Then DecAdd = Small(u + v, s) Else DecAdd = SumOf(VarPtr(A), VarPtr(B), False)
End Function

Public Function DecSub(ByVal A As Decimal, ByVal B As Decimal) As Decimal
    Dim u As LongLong, v As LongLong, s As Long
    If BothSmall(VarPtr(A), VarPtr(B), u, v, s) Then DecSub = Small(u - v, s) Else DecSub = SumOf(VarPtr(A), VarPtr(B), True)
End Function

' A + B, or (Minus) A - B.
Private Function SumOf(ByVal A As LongLong, ByVal B As LongLong, ByVal Minus As Boolean) As Decimal
    Dim x As Limbs, y As Limbs, px As LongLong, py As LongLong, s As Long, na As Boolean, nb As Boolean, i As Long, c As LongLong, t As LongLong
    px = VarPtr(x)
    py = VarPtr(y)
    s = SameScale(A, B, px, py)
    na = MemByte(A + 3) <> 0
    nb = (MemByte(B + 3) <> 0) Xor Minus
    If na = nb Then
        For i = 0 To 7
            c = c + MemLongLong(px + i * 8) + MemLongLong(py + i * 8)
            MemLongLong(px + i * 8) = c And M31
            c = ShiftRight(c, 31)
        Next
    Else
        If LimbsCompared(px, py, 8) < 0 Then
            t = px
            px = py
            py = t
            na = nb
        End If
        For i = 0 To 7
            t = MemLongLong(px + i * 8) - MemLongLong(py + i * 8) - c
            c = 0
            If t < 0 Then t = t + B31: c = 1
            MemLongLong(px + i * 8) = t
        Next
    End If
    SumOf = Fit(px, 8, s, na, False)
End Function

Public Function DecMul(ByVal A As Decimal, ByVal B As Decimal) As Decimal
    DecMul = ProductOf(VarPtr(A), VarPtr(B))
End Function

' A / B with as many digits as fit; error 11 when B is 0.
Public Function DecDiv(ByVal A As Decimal, ByVal B As Decimal) As Decimal
    DecDiv = QuotientOf(VarPtr(A), VarPtr(B))
End Function

' L Op R (1 +, 2 -, 3 *, 4 /) of two Variants that hold Decimals, in Out.
Public Sub DecVariants(ByVal Op As Long, ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim u As LongLong, v As LongLong, s As Long, d As Decimal
    If Op <= 2 Then
        If BothSmall(L, R, u, v, s) Then
            If Op = 1 Then u = u + v Else u = u - v
            v = s * 65536 + 14
            If u < 0 Then u = -u: v = v + B31
            MemLongLong(Out) = v
            MemLongLong(Out + 8) = u
            Exit Sub
        End If
        d = SumOf(L, R, Op = 2)
    ElseIf Op = 3 Then
        d = ProductOf(L, R)
    Else
        d = QuotientOf(L, R)
    End If
    MemLongLong(Out) = MemLongLong(VarPtr(d)) + 14
    MemLongLong(Out + 8) = MemLongLong(VarPtr(d) + 8)
End Sub

' The product, quotient: A and B are the addresses of Decimals or of Variants that hold them.
Private Function ProductOf(ByVal A As LongLong, ByVal B As LongLong) As Decimal
    Dim wa As LongLong, wb As LongLong, s As Long, neg As Boolean, u As LongLong, v As LongLong
    Dim x As Limbs, y As Limbs, r As Limbs, i As Long, j As Long, c As LongLong, p As LongLong
    wa = MemLongLong(A)
    wb = MemLongLong(B)
    s = (ShiftRight(wa, 16) And 255) + (ShiftRight(wb, 16) And 255)
    neg = ((wa Xor wb) And B31) <> 0
    If ShiftRight(wa Or wb, 32) = 0 And s <= 28 Then
        u = MemLongLong(A + 8)
        v = MemLongLong(B + 8)
        If BitLength(u) + BitLength(v) <= 62 Then
            u = u * v
            If neg Then u = -u
            ProductOf = Small(u, s)
            Exit Function
        End If
    End If
    LimbsOf A, VarPtr(x)
    LimbsOf B, VarPtr(y)
    For i = 0 To 3
        c = 0
        u = MemLongLong(VarPtr(x) + i * 8)
        p = VarPtr(r) + i * 8
        For j = 0 To 3
            c = c + MemLongLong(p + j * 8) + u * MemLongLong(VarPtr(y) + j * 8)
            MemLongLong(p + j * 8) = c And M31
            c = ShiftRight(c, 31)
        Next
        MemLongLong(p + 32) = c
    Next
    ProductOf = Fit(VarPtr(r), 8, s, neg, False)
End Function

Private Function QuotientOf(ByVal A As LongLong, ByVal B As LongLong) As Decimal
    Dim wa As LongLong, wb As LongLong, u As LongLong, v As LongLong, sa As Long, sb As Long, neg As Boolean
    Dim x As Limbs, y As Limbs, q As Limbs, s As Long, rest As Boolean, k As Long, n As Long
    wa = MemLongLong(A)
    wb = MemLongLong(B)
    u = MemLongLong(A + 8)
    v = MemLongLong(B + 8)
    sa = ShiftRight(wa, 16) And 255
    sb = ShiftRight(wb, 16) And 255
    neg = ((wa Xor wb) And B31) <> 0
    If ShiftRight(wb, 32) = 0 Then
        If v = 0 Then RaiseNumber 11
        If ShiftRight(wa, 32) = 0 And u >= 0 And v > 0 And sa >= sb Then
            If u Mod v = 0 Then
                u = u \ v
                If neg Then u = -u
                QuotientOf = Small(u, sa - sb)
                Exit Function
            End If
        End If
    End If
    If ShiftRight(wb, 32) = 0 And v > 0 And v <= M31 Then
        ' a small divisor: digits by nines, until nothing is left or there are more than fit
        LimbsOf A, VarPtr(x)
        n = Used(VarPtr(x), 4)
        u = OverSmall(VarPtr(x), n, v)
        n = Used(VarPtr(x), n)
        s = sa - sb
        Do While u <> 0 Or s < 0
            k = 29 - s
            If k = 0 Then Exit Do
            If s >= 0 Then If BitCount(VarPtr(x), n) > 96 Then Exit Do
            If k > 9 Then k = 9
            wa = Ten(k)
            u = u * wa
            wb = u \ v
            u = u - wb * v
            TimesSmall VarPtr(x), n, wa, wb
            s = s + k
        Loop
        If u = 0 And s <> sa - sb Then DropZeros VarPtr(x), n, s
        QuotientOf = Fit(VarPtr(x), n, s, neg, u <> 0)
        Exit Function
    End If
    ' K more digits: a quotient of at least 97 bits or with 29 decimals, one more than a Decimal has, so that one
    ' rounding follows
    LimbsOf A, VarPtr(x)
    LimbsOf B, VarPtr(y)
    n = Used(VarPtr(x), 4)
    If n = 0 Then Exit Function
    k = (97 - BitCount(VarPtr(x), n) + BitCount(VarPtr(y), 4)) * 30103 \ 100000 + 2
    If k < sb - sa Then k = sb - sa
    If k > 29 - sa + sb Then k = 29 - sa + sb
    TimesTen VarPtr(x), n, k
    s = sa - sb + k
    rest = LongDivide(VarPtr(x), n, VarPtr(y), VarPtr(q))
    If Not rest Then DropZeros VarPtr(q), n, s
    QuotientOf = Fit(VarPtr(q), n, s, neg, rest)
End Function

' The M limbs at X (up to 11) / the 4 at Y (at least 2^31): the quotient in Q (M limbs), True when a remainder is left.
' Knuth's algorithm D. X and Y are changed.
Private Function LongDivide(ByVal X As LongLong, ByVal M As Long, ByVal Y As LongLong, ByVal Q As LongLong) As Boolean
    Dim n As Long, j As Long, i As Long, f As LongLong, t1 As LongLong, t2 As LongLong, h As LongLong, r As LongLong, c As LongLong, t As LongLong, p As LongLong, inv As LongLong
    n = Used(Y, 4)
    If M < n Then M = n
    i = M
    f = ShiftLeft(1, 31 - BitLength(MemLongLong(Y + n * 8 - 8)))
    TimesSmall X, i, f, 0
    TimesSmall Y, n, f, 0
    t1 = MemLongLong(Y + n * 8 - 8)
    t2 = MemLongLong(Y + n * 8 - 16)
    inv = B62 \ t1
    For j = M - n To 0 Step -1
        p = X + j * 8
        t = MemLongLong(p + n * 8) * B31 + MemLongLong(p + n * 8 - 8)
        h = MulHigh(t, inv)
        r = t - h * t1
        Do While r >= t1
            h = h + 1
            r = r - t1
        Loop
        Do While h >= B31 Or h * t2 > r * B31 + MemLongLong(p + n * 8 - 16)
            h = h - 1
            r = r + t1
            If r >= B31 Then Exit Do
        Loop
        c = 0
        For i = 0 To n - 1
            c = c + h * MemLongLong(Y + i * 8)
            t = MemLongLong(p + i * 8) - (c And M31)
            c = ShiftRight(c, 31)
            If t < 0 Then t = t + B31: c = c + 1
            MemLongLong(p + i * 8) = t
        Next
        t = MemLongLong(p + n * 8) - c
        If t < 0 Then
            h = h - 1
            c = 0
            For i = 0 To n - 1
                c = c + MemLongLong(p + i * 8) + MemLongLong(Y + i * 8)
                MemLongLong(p + i * 8) = c And M31
                c = ShiftRight(c, 31)
            Next
        End If
        MemLongLong(p + n * 8) = 0
        MemLongLong(Q + j * 8) = h
    Next
    LongDivide = BitCount(X, n) <> 0
End Function

' Takes away zeros at the end of a fraction.
Private Sub DropZeros(ByVal P As LongLong, ByVal N As Long, ByRef Scl As Long)
    Dim t As Limbs, k As Long, v As LongLong, q As LongLong
    N = Used(P, N)
    If N = 0 Then Scl = 0: Exit Sub
    If N <= 2 Then
        v = MemLongLong(P) + MemLongLong(P + 8) * B31
        Do While Scl > 0
            q = v \ 10
            If q * 10 <> v Then Exit Do
            v = q
            Scl = Scl - 1
        Loop
        MemLongLong(P) = v And M31
        MemLongLong(P + 8) = ShiftRight(v, 31)
        Exit Sub
    End If
    k = 9
    Do While k > 0
        If Scl < k Or (MemLongLong(P) And (ShiftLeft(1, k) - 1)) <> 0 Then
            k = k \ 2
        Else
            MemCopy VarPtr(t), P, 96
            If OverSmall(VarPtr(t), N, Ten(k)) = 0 Then
                MemCopy P, VarPtr(t), 96
                Scl = Scl - k
            Else
                k = k \ 2
            End If
        End If
    Loop
End Sub

' -1, 0 or 1.
Public Function DecCompare(ByVal A As Decimal, ByVal B As Decimal) As Long
    Dim u As LongLong, v As LongLong, s As Long, x As Limbs, y As Limbs, na As Boolean, nb As Boolean
    If BothSmall(VarPtr(A), VarPtr(B), u, v, s) Then
        If u < v Then DecCompare = -1 Else DecCompare = -(u > v)
        Exit Function
    End If
    s = SameScale(VarPtr(A), VarPtr(B), VarPtr(x), VarPtr(y))
    na = MemByte(VarPtr(A) + 3) <> 0
    nb = MemByte(VarPtr(B) + 3) <> 0
    s = LimbsCompared(VarPtr(x), VarPtr(y), 8)
    If na = nb Then
        If na Then s = -s
        DecCompare = s
    ElseIf BitCount(VarPtr(x), 8) + BitCount(VarPtr(y), 8) > 0 Then
        If na Then DecCompare = -1 Else DecCompare = 1
    End If
End Function

' ---------------------------------------------------------------- For with a Decimal counter

' Whether the loop goes on.
Public Function DecForGoes(ByVal Counter As Decimal, ByVal Limit As Decimal, ByVal Stp As Decimal) As Boolean
    If MemByte(VarPtr(Stp) + 3) = 0 Then DecForGoes = DecCompare(Counter, Limit) <= 0 Else DecForGoes = DecCompare(Counter, Limit) >= 0
End Function

' Next: adds Stp to the counter at Slot. False when the sum would be too large: the loop ends and the counter stays.
Public Function DecForNext(ByVal Slot As LongLong, ByVal Stp As Decimal) As Boolean
    Dim u As LongLong, v As LongLong, s As Long, r As Decimal, e As ErrRoom
    If BothSmall(Slot, VarPtr(Stp), u, v, s) Then
        r = Small(u + v, s)
        DecForNext = True
    Else
        ErrSave VarPtr(e)
        On Error GoTo TooLarge
        r = SumOf(Slot, VarPtr(Stp), False)
        DecForNext = True
        GoTo Done
TooLarge:
        Resume Done
Done:
        On Error GoTo 0
        TerminateEnd 0, VarPtr(e)       ' the program's Err as it was
    End If
    If DecForNext Then MemCopy Slot, VarPtr(r), 16
End Function

' ---------------------------------------------------------------- Int, Fix and Round

' D without its fraction: Down the whole number at or below it, else toward zero.
Public Function DecWhole(ByVal D As Decimal, ByVal Down As Boolean) As Decimal
    Dim x As Limbs, neg As Boolean, s As Long, mode As Long
    s = MemByte(VarPtr(D) + 2)
    If s = 0 Then DecWhole = D: Exit Function
    neg = MemByte(VarPtr(D) + 3) <> 0
    LimbsOf VarPtr(D), VarPtr(x)
    mode = 2
    If Down And neg Then mode = 3
    DropDigits VarPtr(x), 4, s, False, mode
    DecWhole = Made(VarPtr(x), 0, neg)
End Function

' Round(D, Places): no places half to even, else a half away from zero (as CurRound).
Public Function DecRound(ByVal D As Decimal, ByVal Places As Long) As Decimal
    Dim x As Limbs, s As Long, mode As Long
    If Places < 0 Then RaiseNumber 5
    s = MemByte(VarPtr(D) + 2)
    If Places >= s Then DecRound = D: Exit Function
    LimbsOf VarPtr(D), VarPtr(x)
    If Places > 0 Then mode = 1
    DropDigits VarPtr(x), 4, s - Places, False, mode
    DecRound = Made(VarPtr(x), Places, MemByte(VarPtr(D) + 3) <> 0)
End Function

' ---------------------------------------------------------------- from and to other numbers

' A Double, or (IsSingle) a Single: a whole number that it holds exactly stays as it is, any other is the number of 15
' (7) digits that its text has (as VB6: CDec(0.1) is 0.1).
Public Function DecFromDouble(ByVal D As Double, ByVal IsSingle As Boolean) As Decimal
    Dim b As LongLong, n As LongLong, w As Long, x As Long, t As Limbs, r As Double, m As Long
    b = MemLongLong(VarPtr(D)) And 9223372036854775807^
    If b >= 9218868437227405312^ Then RaiseNumber 6
    If b = 0 Then Exit Function
    r = 9007199254740992#
    w = 15
    If IsSingle Then r = 16777216#: w = 7
    If D <= r And D >= -r Then
        n = D
        If n = D Then DecFromDouble = Small(n, 0): Exit Function
    End If
    n = DoubleDigits(b, w, x)
    If x > 28 Then RaiseNumber 6
    x = w - 1 - x
    ' no zeros at the end: small numbers are worked with fastest
    Do While x > 0
        b = n \ 10
        If b * 10 <> n Then Exit Do
        n = b
        x = x - 1
    Loop
    If x >= 0 And x <= 28 Then
        If D < 0 Then n = -n
        DecFromDouble = Small(n, x)
        Exit Function
    End If
    t.A0 = n And M31
    t.A1 = ShiftRight(n, 31)
    m = 2
    If x < 0 Then
        TimesTen VarPtr(t), m, -x
        x = 0
    End If
    DecFromDouble = Fit(VarPtr(t), m, x, D < 0, False)
End Function

' Text, by the rules of Runtime.NumScan, rounded from all its digits.
Public Function DecFromText(ByVal S As LongLong) As Decimal
    Dim n As LongLong, digs As LongLong, cnt As LongLong, pwr As LongLong, neg As Boolean, p As LongLong, v As LongLong
    Dim t As Limbs, i As Long, take As Long, m As Long
    p = NumScan(S, n, digs, cnt, pwr, neg)
    If p > 0 Then
        ' a 32-bit pattern is a Long, as in StrToDouble
        v = HexOctToInteger(S, n, p, 64)
        If v >= B31 And v <= 4294967295^ Then v = v - 4294967296^
        DecFromText = v
        Exit Function
    End If
    take = 40
    If cnt < 40 Then take = cnt
    For i = 0 To take - 1
        TimesSmall VarPtr(t), m, 10, MemByte(digs + i)
    Next
    MemFree digs
    If cnt = 0 Then Exit Function
    pwr = pwr + cnt - take
    If pwr > 28 Then RaiseNumber 6
    If pwr > 0 Then
        TimesTen VarPtr(t), m, pwr
        pwr = 0
    End If
    If pwr < -1000 Then Exit Function
    DecFromText = Fit(VarPtr(t), m, -pwr, neg, cnt > take)
End Function

' D * 10^Places as a LongLong, half to even: a whole number (Places 0) or a Currency's units (4). Error 6 when it is too
' large.
Public Function DecToUnits(ByVal D As Decimal, ByVal Places As Long) As LongLong
    Dim x As Limbs, k As Long, v As LongLong, neg As Boolean, bits As Long
    LimbsOf VarPtr(D), VarPtr(x)
    k = MemByte(VarPtr(D) + 2) - Places
    neg = MemByte(VarPtr(D) + 3) <> 0
    bits = Used(VarPtr(x), 4)
    If k > 0 Then DropDigits VarPtr(x), bits, k, False, 0 Else TimesTen VarPtr(x), bits, -k
    bits = BitCount(VarPtr(x), 6)
    If bits > 64 Then RaiseNumber 6
    v = x.A0 + x.A1 * B31 + (x.A2 And 3) * 4611686018427387904^
    If bits = 64 Then
        If Not neg Or v <> MINLL Then RaiseNumber 6
        DecToUnits = v
    ElseIf neg Then
        DecToUnits = -v
    Else
        DecToUnits = v
    End If
End Function

' The digits of D's number, a byte each at Buf (29 at most), without zeros in front: how many (0 for the number 0).
Private Function DigitsOf(ByVal D As LongLong, ByVal Buf As LongLong) As Long
    Dim x As Limbs, full As Limbs, pf As LongLong, k As Long, v As LongLong, i As Long, n As Long, t As LongLong
    pf = VarPtr(full)
    LimbsOf D, VarPtr(x)
    For k = 3 To 0 Step -1
        v = OverBillion(VarPtr(x), 4)
        For i = k * 9 + 8 To k * 9 Step -1
            t = v \ 10
            MemByte(pf + i) = v - t * 10
            v = t
        Next
    Next
    k = 0
    Do While k < 36
        If MemByte(pf + k) <> 0 Then Exit Do
        k = k + 1
    Loop
    For i = k To 35
        MemByte(Buf + n) = MemByte(pf + i)
        n = n + 1
    Next
    DigitsOf = n
End Function

' The nearest Double, or (IsSingle) the nearest Single as a Double.
Public Function DecToDouble(ByVal D As Decimal, ByVal IsSingle As Boolean) As Double
    Dim buf As Limbs, n As LongLong, s As Long, r As Double, v As LongLong
    s = MemByte(VarPtr(D) + 2)
    v = MemLongLong(VarPtr(D) + 8)
    If Not IsSingle And s <= 18 And v >= 0 And v <= 9007199254740992^ Then
        If ShiftRight(MemLongLong(VarPtr(D)), 32) = 0 Then
            ' both are exact, so the division rounds once
            r = v
            If s > 0 Then r = r / Ten(s)
            If MemByte(VarPtr(D) + 3) <> 0 Then r = -r
            DecToDouble = r
            Exit Function
        End If
    End If
    n = DigitsOf(VarPtr(D), VarPtr(buf))
    Do While n > 0
        If MemByte(VarPtr(buf) + n - 1) <> 0 Then Exit Do
        n = n - 1
        s = s - 1
    Loop
    If n = 0 Then Exit Function
    MemLongLong(VarPtr(r)) = DigitsToDouble(VarPtr(buf), n, -s, IsSingle)
    If MemByte(VarPtr(D) + 3) <> 0 Then r = -r
    DecToDouble = r
End Function

' All the digits, without zeros at the end of the fraction.
Public Function DecToStr(ByVal D As Decimal) As LongLong
    Dim buf As Limbs, pb As LongLong, n As Long, s As Long, r As LongLong, p As LongLong, i As Long, neg As Long, whole As Long
    pb = VarPtr(buf)
    n = DigitsOf(VarPtr(D), pb)
    If n = 0 Then DecToStr = StrCopy(StrPtr("0")): Exit Function
    s = MemByte(VarPtr(D) + 2)
    Do While s > 0
        If MemByte(pb + n - 1) <> 0 Then Exit Do
        n = n - 1
        s = s - 1
    Loop
    If MemByte(VarPtr(D) + 3) <> 0 Then neg = 1
    ' whole: the digits before the point; the ones missing are zeros
    whole = n - s
    i = whole
    If i < 1 Then i = 1
    If s > 0 Then i = i + s + 1
    r = StrAlloc((i + neg) * 2)
    p = r
    If neg <> 0 Then MemInteger(p) = 45: p = p + 2
    If whole < 1 Then MemInteger(p) = 48: p = p + 2
    For i = 0 To whole - 1
        MemInteger(p) = 48 + MemByte(pb + i)
        p = p + 2
    Next
    If s > 0 Then
        MemInteger(p) = 46
        p = p + 2
        For i = whole To n - 1
            If i < 0 Then MemInteger(p) = 48 Else MemInteger(p) = 48 + MemByte(pb + i)
            p = p + 2
        Next
    End If
    DecToStr = r
End Function
