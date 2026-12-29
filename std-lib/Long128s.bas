Attribute VB_Name = "Long128s"
' Long128 (vb6-lang/00-foundations.md "Long128", 11-numbers.md): what the compiler does not write itself: products, quotients,
' text, and the way from and to Double, Single and Decimal.
'
' In this module the compiler leaves out the tests for overflow of + - and * with Long128s, and ShiftLeft and ShiftRight take a
' Long128 and shift all its 128 bits. So a Long128 here is sometimes a number without a sign: 2^127, the size of the smallest
' Long128, is then below 0 as a Long128.
Option Explicit

Private Const MINL As Long128 = "-170141183460469231731687303715884105728"
Private Const LOW64 As Long128 = "18446744073709551615"              ' the lower half of the bits
Private Const TWO63 As Long128 = "9223372036854775808"
Private Const LASTTEN As Long128 = "17014118346046923173168730371588410572"      ' more than this times 10 is too large
Private Const E18 As Long128 = 1000000000000000000^
Private Const B52 As LongLong = 4503599627370496^

' The numbers of the operators (VariantOps).
Private Const OP_ADD As Long = 1
Private Const OP_SUB As Long = 2

' The lower 64 bits of V.
Private Function LowOf(ByVal V As Long128) As LongLong
    LowOf = MemLongLong(VarPtr(V))
End Function

Private Function HighOf(ByVal V As Long128) As LongLong
    HighOf = MemLongLong(VarPtr(V) + 8)
End Function

' ---------------------------------------------------------------- * \ Mod

' A * B; Over: it is too large (then the result says nothing).
Private Function Product(ByVal A As Long128, ByVal B As Long128, ByRef Over As Boolean) As Long128
    Dim x As LongLong, y As LongLong, neg As Boolean, ha As Long128, hb As Long128, la As Long128, lb As Long128
    Dim p As Long128, h As Long128
    x = LowOf(A)
    y = LowOf(B)
    If x = A And y = B Then Product = A * B: Exit Function
    neg = (A < 0) Xor (B < 0)
    If A < 0 Then A = -A
    If B < 0 Then B = -B
    ha = ShiftRight(A, 64)
    hb = ShiftRight(B, 64)
    If ha <> 0 And hb <> 0 Then Over = True: Exit Function
    la = A And LOW64
    lb = B And LOW64
    p = la * lb
    h = ha * lb + la * hb
    ' (2^127 at most, which is below 0 here)
    If h < 0 Or h > TWO63 Then Over = True: Exit Function
    h = h + ShiftRight(p, 64)
    If h > TWO63 Then Over = True: Exit Function
    p = ShiftLeft(h, 64) Or (p And LOW64)
    If p < 0 Then
        If Not neg Or p <> MINL Then Over = True: Exit Function
    End If
    If neg Then Product = -p Else Product = p
End Function

Public Function L128Mul(ByVal A As Long128, ByVal B As Long128) As Long128
    Dim over As Boolean
    L128Mul = Product(A, B, over)
    If over Then RaiseNumber 6
End Function

' N \ D, both without a sign (at most 2^127), D not 0; Rest gets what is left.
Private Function Divided(ByVal N As Long128, ByVal D As Long128, ByRef Rest As Long128) As Long128
    Dim q As Long128, r As Long128
    If HighOf(D) = 0 Then
        Asm
            mov rcx, qword ptr [D]
            mov rax, qword ptr [N+8]
            xor edx, edx
            div rcx
            mov qword ptr [q+8], rax
            mov rax, qword ptr [N]
            div rcx
            mov qword ptr [q], rax
            mov qword ptr [r], rdx
        End Asm
        Rest = r
        Divided = q
        Exit Function
    End If
    If D < 0 Then
        ' 2^127
        If N = D Then Rest = 0: Divided = 1 Else Rest = N
        Exit Function
    End If
    If N >= 0 And N < D Then Rest = N: Exit Function
    ' (N \ 2) \ (the upper 64 bits of D, moved up as far as it goes) gives the quotient or one more; one less of it is right or one
    ' too small
    Asm
        mov rdx, qword ptr [D+8]
        mov rax, qword ptr [D]
        bsr rcx, rdx
        xor ecx, 63
        shld rdx, rax, cl
        mov r8, rdx
        mov rdx, qword ptr [N+8]
        mov rax, qword ptr [N]
        shrd rax, rdx, 1
        shr rdx, 1
        div r8
        xor ecx, 63
        shr rax, cl
        sub rax, 1
        adc rax, 0
        mov qword ptr [q], rax
    End Asm
    r = N - q * D
    If r < 0 Or r >= D Then q = q + 1: r = r - D
    Rest = r
    Divided = q
End Function

Public Function L128Div(ByVal A As Long128, ByVal B As Long128) As Long128
    Dim x As LongLong, y As LongLong, r As Long128, neg As Boolean
    If B = 0 Then RaiseNumber 11
    If B = -1 Then
        If A = MINL Then RaiseNumber 6
        L128Div = -A
        Exit Function
    End If
    x = LowOf(A)
    y = LowOf(B)
    If x = A And y = B Then L128Div = x \ y: Exit Function
    neg = (A < 0) Xor (B < 0)
    If A < 0 Then A = -A
    If B < 0 Then B = -B
    r = Divided(A, B, r)
    If neg Then L128Div = -r Else L128Div = r
End Function

Public Function L128Mod(ByVal A As Long128, ByVal B As Long128) As Long128
    Dim x As LongLong, y As LongLong, r As Long128, q As Long128, neg As Boolean
    If B = 0 Then RaiseNumber 11
    If B = -1 Then Exit Function
    x = LowOf(A)
    y = LowOf(B)
    If x = A And y = B Then L128Mod = x Mod y: Exit Function
    neg = (A < 0)
    If neg Then A = -A
    If B < 0 Then B = -B
    q = Divided(A, B, r)
    If neg Then L128Mod = -r Else L128Mod = r
End Function

' + - * of two Long128s for a Variant: a Long128, or a Double when it is too large.
Public Sub L128Variant(ByVal Op As Long, ByVal Out As LongLong, ByVal A As Long128, ByVal B As Long128)
    Dim r As Long128, over As Boolean, x As Double, y As Double
    If Op = OP_ADD Then
        r = A + B
        over = ((A Xor r) And (B Xor r)) < 0
    ElseIf Op = OP_SUB Then
        r = A - B
        over = ((A Xor B) And (A Xor r)) < 0
    Else
        r = Product(A, B, over)
    End If
    If Not over Then PutLong128 Out, r: Exit Sub
    x = L128ToDouble(A, False)
    y = L128ToDouble(B, False)
    If Op = OP_ADD Then
        PutDouble Out, x + y
    ElseIf Op = OP_SUB Then
        PutDouble Out, x - y
    Else
        PutDouble Out, x * y
    End If
End Sub

Public Sub PutLong128(ByVal Out As LongLong, ByVal V As Long128)
    MemLongLong(Out) = 128
    MemLong128(Out + 8) = V
End Sub

' ---------------------------------------------------------------- text

Public Function L128ToStr(ByVal V As Long128) As LongLong
    Dim part(0 To 2) As LongLong, m As Long128, r As Long128, k As Long, i As Long, n As Long, s As LongLong, d As LongLong, first As Long
    d = LowOf(V)
    If d = V Then L128ToStr = StrFromLongLong(d): Exit Function
    m = V
    If V < 0 Then m = -V
    m = Divided(m, E18, r)
    part(0) = LowOf(r)
    m = Divided(m, E18, r)
    part(1) = LowOf(r)
    part(2) = LowOf(m)
    ' how many digits
    k = 2
    If part(2) = 0 Then k = 1
    d = part(k)
    Do While d > 0
        n = n + 1
        d = d \ 10
    Loop
    n = n + k * 18
    If V < 0 Then first = 1
    s = StrAlloc((n + first) * 2)
    If V < 0 Then MemInteger(s) = 45
    k = 0
    For i = 0 To n - 1
        If i > 0 And i Mod 18 = 0 Then k = k + 1
        d = part(k) \ 10
        MemInteger(s + (first + n - 1 - i) * 2) = 48 + (part(k) - d * 10)
        part(k) = d
    Next
    L128ToStr = s
End Function

' The digits of V's bits: hexadecimal (DigitBits 4) or octal (3).
Public Function L128ToBits(ByVal V As Long128, ByVal DigitBits As Long) As LongLong
    Dim t As Long128, n As Long, r As LongLong, i As Long, d As Long, mask As LongLong
    t = V
    Do
        n = n + 1
        t = ShiftRight(t, DigitBits)
    Loop While t <> 0
    r = StrAlloc(n * 2)
    mask = 7
    If DigitBits = 4 Then mask = 15
    For i = n - 1 To 0 Step -1
        d = LowOf(V) And mask
        If d > 9 Then d = d + 7
        MemInteger(r + i * 2) = 48 + d
        V = ShiftRight(V, DigitBits)
    Next
    L128ToBits = r
End Function

' Text by the rules of Runtime.NumScan, rounded half to even; &H and &O give the pattern of 128 bits.
Public Function L128FromText(ByVal S As LongLong) As Long128
    Dim n As LongLong, digs As LongLong, cnt As LongLong, pwr As LongLong, neg As Boolean, p As LongLong
    Dim v As Long128, k As LongLong, i As LongLong, d As Long, bad As Boolean
    p = NumScan(S, n, digs, cnt, pwr, neg)
    If p > 0 Then L128FromText = PatternOf(S, n, p): Exit Function
    ' how many digits are before the point
    k = cnt + pwr
    If cnt = 0 Or k < 0 Then MemFree digs: Exit Function
    If k > 39 Then MemFree digs: RaiseNumber 6
    For i = 0 To k - 1
        d = 0
        If i < cnt Then d = MemByte(digs + i)
        If v > LASTTEN Then bad = True: Exit For
        v = v * 10 + d
    Next
    If k < cnt And Not bad Then
        ' (there are no zeros at the end)
        d = MemByte(digs + k)
        If d > 5 Or (d = 5 And (k + 1 < cnt Or (LowOf(v) And 1) = 1)) Then v = v + 1
    End If
    MemFree digs
    If v < 0 Then
        If Not neg Or v <> MINL Then bad = True
    End If
    If bad Then RaiseNumber 6
    If neg Then L128FromText = -v Else L128FromText = v
End Function

' The hexadecimal or octal digits after the "&", from unit I of the text on (as Runtime.HexOctRead).
Private Function PatternOf(ByVal S As LongLong, ByVal N As LongLong, ByVal I As LongLong) As Long128
    Dim u As Long, sh As Long, d As Long, used As Long, v As Long128
    used = -1
    sh = 3
    If I < N Then
        u = NumUnit(S, I)
        If u = 72 Or u = 104 Then
            sh = 4
            I = I + 1
        ElseIf u = 79 Or u = 111 Then
            I = I + 1
        End If
    End If
    Do While I < N
        u = NumUnit(S, I)
        If u >= 48 And u <= 57 Then
            d = u - 48
        ElseIf u >= 65 And u <= 70 Then
            d = u - 55
        ElseIf u >= 97 And u <= 102 Then
            d = u - 87
        Else
            Exit Do
        End If
        If sh = 3 And d > 7 Then Exit Do
        If used < 0 Then used = 0
        If used > 0 Then
            used = used + sh
        ElseIf d > 0 Then
            used = BitLength(d)
        End If
        ' (read to the end first: bad text is error 13 before the overflow)
        If used > 128 Then used = 129 Else v = ShiftLeft(v, sh) Or d
        I = I + 1
    Loop
    If used < 0 Then RaiseNumber 13
    Do While I < N
        If Not IsNumBlank(NumUnit(S, I)) Then RaiseNumber 13
        I = I + 1
    Loop
    If used > 128 Then RaiseNumber 6
    PatternOf = v
End Function

' ---------------------------------------------------------------- Double, Single, Decimal

' Rounded half to even; error 6 when it is too large or no number.
Public Function L128FromDouble(ByVal D As Double) As Long128
    Dim n As LongLong, bits As LongLong, v As Long128, e As Long
    If D > -9E+18 And D < 9E+18 Then
        n = D
        L128FromDouble = n
        Exit Function
    End If
    bits = MemLongLong(VarPtr(D))
    e = ShiftRight(bits, 52) And 2047
    If e >= 1150 Then
        ' 2^127 or more, but -2^127 is the smallest
        If D <> -1.7014118346046923E+38 Then RaiseNumber 6
        L128FromDouble = MINL
        Exit Function
    End If
    v = (bits And (B52 - 1)) + B52
    v = ShiftLeft(v, e - 1075)
    If D < 0 Then L128FromDouble = -v Else L128FromDouble = v
End Function

' The nearest Double, or (IsSingle) the nearest Single.
Public Function L128ToDouble(ByVal V As Long128, ByVal IsSingle As Boolean) As Double
    Dim n As LongLong, m As Long128, t As Long128, k As Long, r As Double
    n = LowOf(V)
    If n = V Then
        If IsSingle Then L128ToDouble = CSng(n) Else L128ToDouble = n
        Exit Function
    End If
    m = V
    If V < 0 Then m = -V
    ' its upper 62 bits, the last one 1 when anything follows that is not 0: rounded once
    k = BitLength(HighOf(m)) + 2
    t = ShiftRight(m, k)
    If ShiftLeft(t, k) <> m Then t = t Or 1
    n = LowOf(t)
    If IsSingle Then r = CSng(n) Else r = n
    Do While k > 30
        r = r * 1073741824#
        k = k - 30
    Loop
    r = r * ShiftLeft(1, k)
    If V < 0 Then L128ToDouble = -r Else L128ToDouble = r
End Function

' Rounded half to even.
Public Function L128FromDecimal(ByVal D As Decimal) As Long128
    Dim v As Long128, scl As Long, p As Long128, r As Long128, i As Long
    MemLongLong(VarPtr(v)) = MemLongLong(VarPtr(D) + 8)
    MemLong(VarPtr(v) + 8) = MemLong(VarPtr(D) + 4)
    scl = MemByte(VarPtr(D) + 2)
    If scl > 0 Then
        p = 1
        For i = 1 To scl
            p = p * 10
        Next
        v = Divided(v, p, r)
        r = r + r
        If r > p Or (r = p And (LowOf(v) And 1) = 1) Then v = v + 1
    End If
    If MemByte(VarPtr(D) + 3) <> 0 Then L128FromDecimal = -v Else L128FromDecimal = v
End Function

' Whether V is beyond the Decimals, whose numbers are below 2^96.
Private Function PastDecimals(ByVal V As Long128) As Boolean
    If V < 0 Then V = -V
    PastDecimals = ShiftRight(V, 96) <> 0
End Function

Public Function L128ToDecimal(ByVal V As Long128) As Decimal
    Dim m As Long128, d As Decimal
    If PastDecimals(V) Then RaiseNumber 6
    m = V
    If V < 0 Then m = -V: MemByte(VarPtr(d) + 3) = 128
    MemLongLong(VarPtr(d) + 8) = LowOf(m)
    MemLong(VarPtr(d) + 4) = MemLong(VarPtr(m) + 8)
    L128ToDecimal = d
End Function

' -1, 0 or 1: V compared with a Decimal, exactly.
Public Function L128CompareDec(ByVal V As Long128, ByVal D As Decimal) As Long
    If PastDecimals(V) Then L128CompareDec = Sgn(V) Else L128CompareDec = DecCompare(L128ToDecimal(V), D)
End Function
