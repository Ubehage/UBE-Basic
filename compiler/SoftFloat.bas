Attribute VB_Name = "SoftFloat"
' Single and Double numbers worked out in whole numbers (compiler/DESIGN.md "Numbers with a fraction").
' The seed is VB6, whose own Double arithmetic keeps x87 extended precision, so the compiler never uses
' Double: a value is the text of its IEEE binary64 bits, 16 hex digits ("3FF8000000000000" is 1.5). A
' Single is kept as the Double of the same value. Every operation rounds once, half to even, from the
' exact result, as SSE2 does at run time, so a constant gets the bits the same expression gets there.
' Functions only, no state.
'
' Inside, a whole number of any size is an array of Longs, 15 bits each, lowest first, with no high zero
' limbs (zero is one limb 0): a product of two limbs fits a Long.
Option Explicit

Private Const LBITS As Long = 15
Private Const LBASE As Long = 32768
Private Const LMASK As Long = 32767
Private Const HEXDIGITS As String = "0123456789ABCDEF"

' ---------------------------------------------------------------- whole numbers of any size

Private Sub BnSet(ByRef R() As Long, ByVal V As Long)
    ' V >= 0
    Dim n As Long
    If V < LBASE Then
        ReDim R(0)
        R(0) = V
        Exit Sub
    End If
    ReDim R(2)
    Do While V > 0
        R(n) = V And LMASK
        V = V \ LBASE
        n = n + 1
    Loop
    ReDim Preserve R(n - 1)
End Sub

Private Sub BnNorm(ByRef R() As Long)
    Dim n As Long
    n = UBound(R)
    Do While n > 0
        If R(n) <> 0 Then Exit Do
        n = n - 1
    Loop
    If n < UBound(R) Then ReDim Preserve R(n)
End Sub

Private Function BnIsZero(ByRef A() As Long) As Boolean
    BnIsZero = (UBound(A) = 0 And A(0) = 0)
End Function

Private Sub BnCopy(ByRef A() As Long, ByRef R() As Long)
    Dim i As Long
    ReDim R(UBound(A))
    For i = 0 To UBound(A)
        R(i) = A(i)
    Next
End Sub

' A = A * M + V, 0 <= M, V < 32768
Private Sub BnMulAddSmall(ByRef A() As Long, ByVal M As Long, ByVal V As Long)
    Dim i As Long, carry As Long, t As Long, n As Long
    n = UBound(A)
    carry = V
    For i = 0 To n
        t = A(i) * M + carry
        A(i) = t And LMASK
        carry = t \ LBASE
    Next
    Do While carry > 0
        n = n + 1
        ReDim Preserve A(n)
        A(n) = carry And LMASK
        carry = carry \ LBASE
    Loop
    BnNorm A
End Sub

' A = A \ D, the remainder returned; 0 < D < 32768
Private Function BnDivSmall(ByRef A() As Long, ByVal D As Long) As Long
    Dim i As Long, r As Long, t As Long
    For i = UBound(A) To 0 Step -1
        t = r * LBASE + A(i)
        A(i) = t \ D
        r = t - A(i) * D
    Next
    BnNorm A
    BnDivSmall = r
End Function

Private Sub BnMul(ByRef A() As Long, ByRef B() As Long, ByRef R() As Long)
    Dim i As Long, j As Long, t As Long, carry As Long, na As Long, nb As Long
    na = UBound(A): nb = UBound(B)
    ReDim R(na + nb + 1)
    For i = 0 To na
        If A(i) <> 0 Then
            carry = 0
            For j = 0 To nb
                t = R(i + j) + A(i) * B(j) + carry
                R(i + j) = t And LMASK
                carry = t \ LBASE
            Next
            j = i + nb + 1
            Do While carry > 0
                t = R(j) + carry
                R(j) = t And LMASK
                carry = t \ LBASE
                j = j + 1
            Loop
        End If
    Next
    BnNorm R
End Sub

' A = A + B
Private Sub BnAdd(ByRef A() As Long, ByRef B() As Long)
    Dim i As Long, carry As Long, t As Long, n As Long
    n = UBound(A)
    If UBound(B) > n Then
        n = UBound(B)
        ReDim Preserve A(n)
    End If
    For i = 0 To n
        t = A(i) + carry
        If i <= UBound(B) Then t = t + B(i)
        A(i) = t And LMASK
        carry = t \ LBASE
    Next
    If carry > 0 Then
        ReDim Preserve A(n + 1)
        A(n + 1) = carry
    End If
End Sub

' A = A - B, A >= B
Private Sub BnSub(ByRef A() As Long, ByRef B() As Long)
    Dim i As Long, borrow As Long, t As Long
    For i = 0 To UBound(A)
        t = A(i) - borrow
        If i <= UBound(B) Then t = t - B(i)
        If t < 0 Then
            t = t + LBASE
            borrow = 1
        Else
            borrow = 0
        End If
        A(i) = t
    Next
    BnNorm A
End Sub

Private Function BnCmp(ByRef A() As Long, ByRef B() As Long) As Long
    Dim i As Long
    If UBound(A) <> UBound(B) Then
        If UBound(A) > UBound(B) Then BnCmp = 1 Else BnCmp = -1
        Exit Function
    End If
    For i = UBound(A) To 0 Step -1
        If A(i) <> B(i) Then
            If A(i) > B(i) Then BnCmp = 1 Else BnCmp = -1
            Exit Function
        End If
    Next
End Function

Private Function BnBitLen(ByRef A() As Long) As Long
    Dim n As Long, top As Long
    n = UBound(A)
    top = A(n)
    BnBitLen = n * LBITS
    Do While top > 0
        BnBitLen = BnBitLen + 1
        top = top \ 2
    Loop
End Function

Private Function BnBit(ByRef A() As Long, ByVal K As Long) As Long
    Dim limb As Long, b As Long
    limb = K \ LBITS
    If limb > UBound(A) Then Exit Function
    b = K - limb * LBITS
    BnBit = (A(limb) \ Pow2(b)) And 1
End Function

Private Function Pow2(ByVal K As Long) As Long
    ' 0 <= K <= 30
    Dim i As Long
    Pow2 = 1
    For i = 1 To K
        Pow2 = Pow2 * 2
    Next
End Function

' A = A * 2^N
Private Sub BnShl(ByRef A() As Long, ByVal N As Long)
    Dim limbs As Long, bits As Long, i As Long, n0 As Long, m As Long, carry As Long, t As Long
    If N <= 0 Or BnIsZero(A) Then Exit Sub
    limbs = N \ LBITS
    bits = N - limbs * LBITS
    n0 = UBound(A)
    ReDim Preserve A(n0 + limbs + 1)
    For i = n0 To 0 Step -1
        A(i + limbs) = A(i)
    Next
    For i = 0 To limbs - 1
        A(i) = 0
    Next
    If bits > 0 Then
        m = Pow2(bits)
        carry = 0
        For i = limbs To n0 + limbs + 1
            t = A(i) * m + carry
            A(i) = t And LMASK
            carry = t \ LBASE
        Next
    End If
    BnNorm A
End Sub

' A = A \ 2^N. What was dropped, for rounding: 0 nothing, 1 below half, 2 exactly half, 3 above half.
Private Function BnShr(ByRef A() As Long, ByVal N As Long) As Long
    Dim limbs As Long, bits As Long, i As Long, n0 As Long, half As Boolean, rest As Boolean, m As Long
    If N <= 0 Then Exit Function
    If BnIsZero(A) Then Exit Function
    ' the bit just below the cut, and whether any bit under it is set
    half = (BnBit(A, N - 1) = 1)
    limbs = (N - 1) \ LBITS
    For i = 0 To limbs - 1
        If i > UBound(A) Then Exit For
        If A(i) <> 0 Then rest = True: Exit For
    Next
    If Not rest And limbs <= UBound(A) Then
        bits = (N - 1) - limbs * LBITS
        If (A(limbs) And (Pow2(bits) - 1)) <> 0 Then rest = True
    End If
    If half Then
        If rest Then BnShr = 3 Else BnShr = 2
    Else
        If rest Then BnShr = 1
    End If
    ' the shift
    limbs = N \ LBITS
    bits = N - limbs * LBITS
    n0 = UBound(A)
    If limbs > n0 Then
        ReDim A(0)
        Exit Function
    End If
    For i = 0 To n0 - limbs
        A(i) = A(i + limbs)
    Next
    ReDim Preserve A(n0 - limbs)
    If bits > 0 Then
        m = Pow2(bits)
        For i = 0 To UBound(A)
            A(i) = A(i) \ m
            If i < UBound(A) Then A(i) = A(i) + (A(i + 1) And (m - 1)) * Pow2(LBITS - bits)
        Next
    End If
    BnNorm A
End Function

' Q = A \ B, R = A Mod B, B not zero
Private Sub BnDivMod(ByRef A() As Long, ByRef B() As Long, ByRef Q() As Long, ByRef R() As Long)
    Dim k As Long, i As Long, d() As Long, one() As Long
    BnCopy A, R
    BnSet Q, 0
    k = BnBitLen(A) - BnBitLen(B)
    If k < 0 Then Exit Sub
    BnCopy B, d
    BnShl d, k
    For i = k To 0 Step -1
        If BnCmp(R, d) >= 0 Then
            BnSub R, d
            BnSet one, 1
            BnShl one, i
            BnAdd Q, one
        End If
        If i > 0 Then BnShr d, 1
    Next
End Sub

Private Sub BnFromDecimal(ByVal Digits As String, ByRef R() As Long)
    Dim i As Long
    BnSet R, 0
    For i = 1 To Len(Digits)
        BnMulAddSmall R, 10, Asc(Mid$(Digits, i, 1)) - 48
    Next
End Sub

Private Function BnToDecimal(ByRef A() As Long) As String
    Dim t() As Long, s As String
    BnCopy A, t
    Do
        s = Chr$(48 + BnDivSmall(t, 10)) & s
    Loop Until BnIsZero(t)
    BnToDecimal = s
End Function

Private Sub BnPow10(ByVal K As Long, ByRef R() As Long)
    Dim i As Long
    BnSet R, 1
    For i = 1 To K
        BnMulAddSmall R, 10, 0
    Next
End Sub

' ---------------------------------------------------------------- rounding and the IEEE formats

' Rounds M * 2^E (Sticky: plus something less than 2^E, not zero) half to even to a multiple of
' 2^Lsb; afterwards E = Lsb. Callers keep E below Lsb - 1 when Sticky is set.
Private Sub RoundAt(ByRef M() As Long, ByRef E As Long, ByVal Lsb As Long, ByVal Sticky As Boolean)
    Dim info As Long
    If E >= Lsb Then
        BnShl M, E - Lsb
        E = Lsb
        Exit Sub
    End If
    info = BnShr(M, Lsb - E)
    E = Lsb
    If Sticky Then
        If info = 0 Then info = 1 Else If info = 2 Then info = 3
    End If
    If info = 3 Or (info = 2 And (M(0) And 1) = 1) Then BnMulAddSmall M, 1, 1
End Sub

' The format's precision, smallest normal exponent and largest exponent.
Private Sub FormatOf(ByVal IsSingle As Boolean, ByRef P As Long, ByRef EMin As Long, ByRef EMax As Long)
    If IsSingle Then
        P = 24: EMin = -126: EMax = 127
    Else
        P = 53: EMin = -1022: EMax = 1023
    End If
End Sub

' Rounds (-1)^Neg * M * 2^E (+ Sticky) to the format and gives its bits as a Double; 0 or 6 (too large).
Private Function ToFloat(ByVal Neg As Boolean, ByRef M() As Long, ByVal E As Long, ByVal Sticky As Boolean, _
    ByVal IsSingle As Boolean, ByRef Bits As String) As Long
    Dim p As Long, emin As Long, emax As Long, t As Long, lsb As Long
    FormatOf IsSingle, p, emin, emax
    If BnIsZero(M) Then Bits = Pack(Neg, M, 0): Exit Function
    t = E + BnBitLen(M) - 1
    lsb = t - (p - 1)
    If lsb < emin - (p - 1) Then lsb = emin - (p - 1)
    RoundAt M, E, lsb, Sticky
    If BnIsZero(M) Then Bits = Pack(Neg, M, 0): Exit Function
    t = E + BnBitLen(M) - 1
    If t > emax Then ToFloat = 6: Exit Function
    Bits = Pack(Neg, M, E)
End Function

' The Double bits of (-1)^Neg * M * 2^E, a value the Double format holds exactly.
Private Function Pack(ByVal Neg As Boolean, ByRef M() As Long, ByVal E As Long) As String
    Dim v() As Long, t As Long, biased As Long, frac() As Long, sh As Long, i As Long, k As Long, d As Long, s As String
    If BnIsZero(M) Then
        If Neg Then Pack = "8000000000000000" Else Pack = "0000000000000000"
        Exit Function
    End If
    BnCopy M, frac
    t = E + BnBitLen(frac) - 1
    If t >= -1022 Then
        ' normal: 53 bits, the top one implied
        sh = BnBitLen(frac) - 53
        If sh > 0 Then BnShr frac, sh Else BnShl frac, -sh
        biased = t + 1023
        BnSet v, 1
        BnShl v, 52
        BnSub frac, v
    Else
        ' subnormal: the value in units of 2^-1074
        If E > -1074 Then BnShl frac, E + 1074 Else BnShr frac, -1074 - E
        biased = 0
    End If
    BnSet v, biased
    BnShl v, 52
    BnAdd v, frac
    For i = 15 To 0 Step -1
        d = 0
        For k = 3 To 0 Step -1
            d = d * 2 + BnBit(v, i * 4 + k)
        Next
        If i = 15 And Neg Then d = d + 8
        s = s & Mid$(HEXDIGITS, d + 1, 1)
    Next
    Pack = s
End Function

' The parts of Double bits: sign, M, E with the value (-1)^Neg * M * 2^E. False for an infinity or NaN.
' The value of one hex digit, either case.
Private Function HexVal(ByVal Ch As String) As Long
    HexVal = InStr(HEXDIGITS, Ch) - 1
    If HexVal < 0 Then HexVal = InStr("0123456789abcdef", Ch) - 1
End Function

Private Function Unpack(ByVal Bits As String, ByRef Neg As Boolean, ByRef M() As Long, ByRef E As Long) As Boolean
    Dim h As Long, i As Long, biased As Long, one() As Long
    For i = 1 To 3
        h = h * 16 + HexVal(Mid$(Bits, i, 1))
    Next
    Neg = (h >= 2048)
    biased = h And 2047
    If biased = 2047 Then Exit Function
    BnSet M, 0
    For i = 4 To 16
        BnMulAddSmall M, 16, HexVal(Mid$(Bits, i, 1))
    Next
    If biased = 0 Then
        E = -1074
    Else
        BnSet one, 1
        BnShl one, 52
        BnAdd M, one
        E = biased - 1075
    End If
    Unpack = True
End Function

' ---------------------------------------------------------------- the values the compiler uses

' A number as written ("1.5", ".5", "1E3", "2D-5") as a Double or Single: 0 or 6 (too large for it).
Public Function SfFromLiteral(ByVal Text As String, ByVal IsSingle As Boolean, ByRef Bits As String) As Long
    Dim p10 As Long, digits As String
    LiteralParts Text, digits, p10
    If digits = "" Then Bits = "0000000000000000": Exit Function
    If Len(digits) + p10 > 400 Then SfFromLiteral = 6: Exit Function
    If Len(digits) + p10 < -400 Then Bits = "0000000000000000": Exit Function
    SfFromLiteral = SfFromDecimal(digits, p10, IsSingle, Bits)
End Function

' A number as written: its digits without leading zeros ("": it is 0) * 10^P10.
Private Sub LiteralParts(ByVal Text As String, ByRef Digits As String, ByRef P10 As Long)
    Dim i As Long, k As Long, ex As Long, neg As Boolean
    k = InStr(UCase$(Text), "E")
    If k = 0 Then k = InStr(UCase$(Text), "D")
    If k > 0 Then
        i = k + 1
        If Mid$(Text, i, 1) = "-" Then neg = True
        If neg Or Mid$(Text, i, 1) = "+" Then i = i + 1
        Do While i <= Len(Text)
            ' an exponent of any length; beyond this every number is 0 or too large
            If ex < 100000 Then ex = ex * 10 + AscW(Mid$(Text, i, 1)) - 48
            i = i + 1
        Loop
        If neg Then ex = -ex
        Text = Left$(Text, k - 1)
    End If
    Digits = Text
    P10 = ex
    i = InStr(Text, ".")
    If i > 0 Then
        Digits = Left$(Text, i - 1) & Mid$(Text, i + 1)
        P10 = ex + i - Len(Text)
    End If
    Do While Left$(Digits, 1) = "0"
        Digits = Mid$(Digits, 2)
    Loop
End Sub

' Digits * 10^Pow10 as the nearest Double or Single, rounded once, as text becomes a number at run time too.
' 0 or 6 (too large). VB6 takes up to 15 digits through 80-bit powers
' of ten and is sometimes one bit off (m90; owner, 2026-12-27).
Public Function SfFromDecimal(ByVal Digits As String, ByVal Pow10 As Long, ByVal IsSingle As Boolean, ByRef Bits As String) As Long
    Dim m() As Long, pm() As Long, r() As Long, den() As Long, q() As Long, rm() As Long, s As Long
    Do While Left$(Digits, 1) = "0"
        Digits = Mid$(Digits, 2)
    Loop
    Do While Right$(Digits, 1) = "0"
        Digits = Left$(Digits, Len(Digits) - 1)
        Pow10 = Pow10 + 1
    Loop
    If Digits = "" Then Bits = "0000000000000000": Exit Function
    BnFromDecimal Digits, m
    If Pow10 >= 0 Then
        BnPow10 Pow10, pm
        BnMul m, pm, r
        SfFromDecimal = ToFloat(False, r, 0, False, IsSingle, Bits)
        Exit Function
    End If
    BnPow10 -Pow10, den
    s = BnBitLen(den) - BnBitLen(m) + 56
    If s < 0 Then s = 0
    BnShl m, s
    BnDivMod m, den, q, rm
    SfFromDecimal = ToFloat(False, q, -s, Not BnIsZero(rm), IsSingle, Bits)
End Function

' A whole number (decimal text, maybe with "-") as a Double or a Single, rounded half to even.
Public Function SfFromWhole(ByVal Value As String, ByVal IsSingle As Boolean, ByRef Bits As String) As Long
    Dim neg As Boolean, m() As Long
    If Left$(Value, 1) = "-" Then neg = True: Value = Mid$(Value, 2)
    BnFromDecimal Value, m
    SfFromWhole = ToFloat(neg, m, 0, False, IsSingle, Bits)
    If neg And Bits = "8000000000000000" Then Bits = "0000000000000000"
End Function

' The Double rounded to a Single (kept as a Double): 0 or 6.
Public Function SfToSingle(ByVal Bits As String, ByRef Result As String) As Long
    Dim neg As Boolean, m() As Long, e As Long
    If Not Unpack(Bits, neg, m, e) Then SfToSingle = 6: Exit Function
    SfToSingle = ToFloat(neg, m, e, False, True, Result)
End Function

' The value rounded half to even to a whole number, as decimal text.
Public Function SfToWhole(ByVal Bits As String) As String
    Dim neg As Boolean, m() As Long, e As Long, info As Long
    If Not Unpack(Bits, neg, m, e) Then Exit Function
    If e >= 0 Then
        BnShl m, e
    Else
        info = BnShr(m, -e)
        If info = 3 Or (info = 2 And (m(0) And 1) = 1) Then BnMulAddSmall m, 1, 1
    End If
    If neg And Not BnIsZero(m) Then SfToWhole = "-" & BnToDecimal(m) Else SfToWhole = BnToDecimal(m)
End Function

' ---- text as numbers, for constants: the rules of std-lib's NumScan (vb6-lang/11-numbers.md)

' The parts of a number in text: 0 and Digits * 10^Pow10; 1 and in Digits the value of a &H or &O form (as
' decimal text); 13 when the text is no number.
Private Function TextParts(ByVal Text As String, ByRef Digits As String, ByRef Pow10 As Long, ByRef Neg As Boolean) As Long
    Dim i As Long, c As String, sign As Long, paren As Boolean, cur As Boolean, point As Boolean, k As Long
    Dim m() As Long, base As Long, d As Long
    Digits = "": Pow10 = 0: Neg = False
    TextParts = 13
    i = InStr(Text, vbNullChar)
    If i > 0 Then Text = Left$(Text, i - 1)
    Text = TrimBlanks(Text)
    If Left$(Text, 1) = "&" Then
        Text = UCase$(Mid$(Text, 2))
        base = 8
        If Left$(Text, 1) = "H" Then base = 16
        If base = 16 Or Left$(Text, 1) = "O" Then Text = Mid$(Text, 2)
        If Text = "" Then Exit Function
        BnSet m, 0
        For i = 1 To Len(Text)
            d = InStr(HEXDIGITS, Mid$(Text, i, 1)) - 1
            If d < 0 Or d >= base Then Exit Function
            BnMulAddSmall m, base, d
        Next
        Digits = BnToDecimal(m)
        TextParts = 1
        Exit Function
    End If
    ' the sign, "(" and "$" before the digits
    i = 1
    Do
        c = Mid$(Text, i, 1)
        If c = "" Then Exit Function
        If c >= "0" And c <= "9" Then Exit Do
        If c = "." Then
            If Not IsDigit(Mid$(Text, i + 1, 1)) Then Exit Function
            Exit Do
        ElseIf c = "+" Or c = "-" Or c = "(" Then
            If sign <> 0 Or paren Then Exit Function
            If c = "(" Then paren = True Else If c = "-" Then sign = -1 Else sign = 1
        ElseIf c = "$" And Not cur Then
            cur = True
        ElseIf Not IsBlankChar(c) Then
            Exit Function
        End If
        i = i + 1
    Loop
    Do
        c = Mid$(Text, i, 1)
        If IsDigit(c) Then
            Digits = Digits & c
            If point Then Pow10 = Pow10 - 1
        ElseIf c = "." And Not point Then
            point = True
        ElseIf c <> "," Or Digits = "" Then
            Exit Do
        End If
        i = i + 1
    Loop
    If c <> "" And InStr("EeDd", c) > 0 Then
        k = i + 1
        c = Mid$(Text, k, 1)
        If c = "+" Or c = "-" Then k = k + 1
        If IsDigit(Mid$(Text, k, 1)) Then
            d = 0
            Do While IsDigit(Mid$(Text, k, 1))
                If d < 1000000 Then d = d * 10 + Asc(Mid$(Text, k, 1)) - 48
                k = k + 1
            Loop
            If c = "-" Then Pow10 = Pow10 - d Else Pow10 = Pow10 + d
            i = k
        End If
    End If
    ' what may follow: ")", one sign, "$"
    Do While i <= Len(Text)
        c = Mid$(Text, i, 1)
        If c = ")" And paren Then
            paren = False
            sign = -2
        ElseIf (c = "+" Or c = "-") And sign = 0 And Not (paren And c = "-") Then
            If c = "-" Then sign = -2 Else sign = 2
        ElseIf c <> "$" And Not IsBlankChar(c) Then
            Exit Function
        End If
        i = i + 1
    Loop
    If paren Then Exit Function
    Do While Left$(Digits, 1) = "0"
        Digits = Mid$(Digits, 2)
    Loop
    Neg = (sign < 0)
    TextParts = 0
End Function

Private Function IsDigit(ByVal C As String) As Boolean
    If C <> "" Then IsDigit = (C >= "0" And C <= "9")
End Function

Private Function IsBlankChar(ByVal C As String) As Boolean
    Select Case AscW(C) And &HFFFF&
    Case 9 To 13, 32, &H85&, &HA0&, &H1680&, &H2000& To &H200A&, &H2028&, &H2029&, &H202F&, &H205F&, &H3000&
        IsBlankChar = True
    End Select
End Function

' Text without the blanks around it, and with the ASCII characters for the full-width ones.
Public Function TrimBlanks(ByVal Text As String) As String
    Dim i As Long, u As Long
    For i = 1 To Len(Text)
        u = AscW(Mid$(Text, i, 1)) And &HFFFF&
        If u >= &HFF01& And u <= &HFF5E& Then Mid$(Text, i, 1) = ChrW$(u - &HFEE0&)
    Next
    Do While Len(Text) > 0
        If Not IsBlankChar(Left$(Text, 1)) Then Exit Do
        Text = Mid$(Text, 2)
    Loop
    Do While Len(Text) > 0
        If Not IsBlankChar(Right$(Text, 1)) Then Exit Do
        Text = Left$(Text, Len(Text) - 1)
    Loop
    TrimBlanks = Text
End Function

' Text as a Double or Single (as StrToDouble): 0, 6 or 13.
Public Function SfFromText(ByVal Text As String, ByVal IsSingle As Boolean, ByRef Bits As String) As Long
    Dim digits As String, p10 As Long, neg As Boolean, r As Long
    r = TextParts(Text, digits, p10, neg)
    If r = 13 Then SfFromText = 13: Exit Function
    If r = 1 Then
        If Not PatternValue(digits) Then SfFromText = 6: Exit Function
        SfFromText = SfFromWhole(digits, IsSingle, Bits)
        Exit Function
    End If
    If digits = "" Then
        Bits = "0000000000000000"
    ElseIf Len(digits) + p10 > 400 Then
        SfFromText = 6: Exit Function
    ElseIf Len(digits) + p10 < -400 Then
        Bits = "0000000000000000"
    Else
        SfFromText = SfFromDecimal(digits, p10, IsSingle, Bits)
    End If
    If neg Then Bits = SfNegate(Bits)
End Function

' Text as a whole number of Bits bits (as StrToInteger), in decimal: 0, 6 or 13. The caller checks a Long's
' or an Integer's range.
Public Function SfWholeFromText(ByVal Text As String, ByVal Bits As Long, ByRef Value As String) As Long
    Dim digits As String, p10 As Long, neg As Boolean, r As Long, m() As Long
    r = TextParts(Text, digits, p10, neg)
    If r = 13 Then SfWholeFromText = 13: Exit Function
    If r = 1 Then
        BnFromDecimal digits, m
        r = BnBitLen(m)
        If r > Bits Then SfWholeFromText = 6: Exit Function
        If r = Bits Then digits = PatternText(m, r)
        Value = digits
        Exit Function
    End If
    SfWholeFromText = WholeOfDigits(digits, p10, neg, Value)
End Function

' Digits (without leading zeros, but "0") * 10^P10 as a whole number, rounded half to even. 0 or 6 (more than 39
' digits: too large for a Long128).
Private Function WholeOfDigits(ByVal Digits As String, ByVal P10 As Long, ByVal Neg As Boolean, ByRef Value As String) As Long
    Dim k As Long, rest As String, m() As Long
    k = Len(Digits) + P10
    If Digits = "" Or k < 0 Then Value = "0": Exit Function
    If k > 39 Then WholeOfDigits = 6: Exit Function
    If P10 >= 0 Then
        Digits = Digits & String$(P10, "0")
    Else
        rest = Mid$(Digits, k + 1)
        Digits = Left$(Digits, k)
    End If
    BnFromDecimal Digits, m
    Do While Right$(rest, 1) = "0"
        rest = Left$(rest, Len(rest) - 1)
    Loop
    If rest > "5" Or (rest = "5" And (m(0) And 1) = 1) Then BnMulAddSmall m, 1, 1
    Value = BnToDecimal(m)
    If Neg And Value <> "0" Then Value = "-" & Value
End Function

' ---------------------------------------------------------------- Currency
' Its value is the decimal text of its units of 1/10000, as the program holds it (Runtime.CurMul and
' the functions after it do the same at run time). Whether it fits 64 bits is for the caller to check.

' A number as written, without its @. 0 or 6 (far too large).
Public Function CyFromLiteral(ByVal Text As String, ByRef Value As String) As Long
    Dim digits As String, p10 As Long
    LiteralParts Text, digits, p10
    CyFromLiteral = WholeOfDigits(digits, p10 + 4, False, Value)
End Function

' Text as CCur reads it. 0, 6 or 13.
Public Function CyFromText(ByVal Text As String, ByRef Value As String) As Long
    Dim digits As String, p10 As Long, neg As Boolean, r As Long
    r = TextParts(Text, digits, p10, neg)
    If r = 13 Then CyFromText = 13: Exit Function
    If r = 1 Then
        If Not PatternValue(digits) Then CyFromText = 6: Exit Function
        Value = MulSigned(digits, "10000")
        Exit Function
    End If
    CyFromText = WholeOfDigits(digits, p10 + 4, neg, Value)
End Function

' The &H or &O number Digits as a number with a fraction reads it: 32 bits are the pattern of a Long, 64
' that of a LongLong. False: it has more bits.
Private Function PatternValue(ByRef Digits As String) As Boolean
    Dim m() As Long, n As Long
    BnFromDecimal Digits, m
    n = BnBitLen(m)
    If n > 64 Then Exit Function
    If n = 32 Or n = 64 Then Digits = PatternText(m, n)
    PatternValue = True
End Function

' A Double's or Single's bits. False: it is no number.
Public Function CyFromFloat(ByVal Bits As String, ByRef Value As String) As Boolean
    Dim neg As Boolean, m() As Long, e As Long, info As Long
    If Not Unpack(Bits, neg, m, e) Then Exit Function
    BnMulAddSmall m, 10000, 0
    If e >= 0 Then
        BnShl m, e
    Else
        info = BnShr(m, -e)
        If info = 3 Or (info = 2 And (m(0) And 1) = 1) Then BnMulAddSmall m, 1, 1
    End If
    Value = BnToDecimal(m)
    If neg And Value <> "0" Then Value = "-" & Value
    CyFromFloat = True
End Function

' A Currency as the bits of the nearest Double or Single.
Public Function CyToFloat(ByVal Value As String, ByVal IsSingle As Boolean) As String
    Dim neg As Boolean, bits As String
    If Left$(Value, 1) = "-" Then neg = True: Value = Mid$(Value, 2)
    If SfFromDecimal(Value, -4, IsSingle, bits) <> 0 Then Exit Function
    If neg Then bits = SfNegate(bits)
    CyToFloat = bits
End Function

' A Currency as a whole number, half to even.
Public Function CyToWhole(ByVal Value As String) As String
    Dim neg As Boolean, r As String
    If Left$(Value, 1) = "-" Then neg = True: Value = Mid$(Value, 2)
    If WholeOfDigits(Value, -4, neg, r) = 0 Then CyToWhole = r
End Function

' A + B, A - B or A * B. 0 or 6 (far too large).
Public Function CyArith(ByVal A As String, ByVal Op As String, ByVal B As String, ByRef Value As String) As Long
    Dim neg As Boolean
    Select Case Op
    Case "+": Value = AddSigned(A, B)
    Case "-": Value = AddSigned(A, Negate(B))
    Case Else
        A = MulSigned(A, B)
        If Left$(A, 1) = "-" Then neg = True: A = Mid$(A, 2)
        CyArith = WholeOfDigits(A, -4, neg, Value)
    End Select
End Function

' A Currency as text (Runtime.StrFromCurrency).
Public Function CyToText(ByVal Value As String) As String
    Dim neg As Boolean, frac As String
    If Left$(Value, 1) = "-" Then neg = True: Value = Mid$(Value, 2)
    Do While Len(Value) < 5
        Value = "0" & Value
    Loop
    frac = Right$(Value, 4)
    Value = Left$(Value, Len(Value) - 4)
    Do While Right$(frac, 1) = "0"
        frac = Left$(frac, Len(frac) - 1)
    Loop
    If frac <> "" Then Value = Value & "." & frac
    If neg Then Value = "-" & Value
    CyToText = Value
End Function

' ---------------------------------------------------------------- Decimal
' Its value is "N|S": the whole number N (with its sign) / 10^S, S from 0 to 28 (std-lib's Decimals does the same at run
' time).

Private Sub DcParts(ByVal Value As String, ByRef N As String, ByRef S As Long)
    Dim i As Long
    i = InStr(Value, "|")
    N = Left$(Value, i - 1)
    S = CLng(Mid$(Value, i + 1))
End Sub

' N / 10^S as a Decimal, rounded once, half to even, to as many digits as fit. Rest: something below the last digit was
' left out (N then has more digits than fit). 0 or 6.
Private Function DcFit(ByVal N As String, ByVal S As Long, ByVal Rest As Boolean, ByRef Value As String) As Long
    Dim neg As Boolean, k As Long, t As String, cut As String
    If Left$(N, 1) = "-" Then neg = True: N = Mid$(N, 2)
    N = StripZeros(N)
    k = Len(N) - 29
    If k < 0 Then k = 0
    If S - k > 28 Then k = S - 28
    Do
        If k = 0 Then
            t = N
        ElseIf k > S Then
            DcFit = 6: Exit Function
        ElseIf k > Len(N) Then
            t = "0"
        Else
            t = StripZeros(Left$(N, Len(N) - k))
            cut = Mid$(N, Len(N) - k + 1)
            Do While Right$(cut, 1) = "0"
                cut = Left$(cut, Len(cut) - 1)
            Loop
            If Rest Then cut = cut & "1"
            If cut > "5" Or (cut = "5" And (Asc(Right$(t, 1)) And 1) = 1) Then t = AddAbs(t, "1")
        End If
        If CompareAbs(t, "79228162514264337593543950335") <= 0 Then Exit Do
        k = k + 1
    Loop
    If neg Then t = Negate(t)
    Value = t & "|" & (S - k)
End Function

' Text as CDec reads it. 0, 6 or 13.
Public Function DcFromText(ByVal Text As String, ByRef Value As String) As Long
    Dim digits As String, p10 As Long, neg As Boolean, r As Long
    r = TextParts(Text, digits, p10, neg)
    If r = 13 Then DcFromText = 13: Exit Function
    If r = 1 Then
        If Not PatternValue(digits) Then DcFromText = 6: Exit Function
        Value = digits & "|0"
        Exit Function
    End If
    digits = StripZeros(digits)
    If digits = "0" Then Value = "0|0": Exit Function
    If p10 > 0 Then
        If Len(digits) + p10 > 29 Then DcFromText = 6: Exit Function
        digits = digits & String$(p10, "0")
        p10 = 0
    End If
    If neg Then digits = "-" & digits
    DcFromText = DcFit(digits, -p10, False, Value)
End Function

' A Double's or Single's bits: a whole number that it holds exactly stays as it is, any other is the number its text has.
' 0 or 6.
Public Function DcFromFloat(ByVal Bits As String, ByVal IsSingle As Boolean, ByRef Value As String) As Long
    Dim w As String, b As String, lim As String
    If SfIsZero(Bits) Then Value = "0|0": Exit Function
    lim = "9007199254740992"
    If IsSingle Then lim = "16777216"
    w = SfToWhole(Bits)
    If w <> "" Then
        If CompareAbs(Replace(w, "-", ""), lim) <= 0 Then
            If SfFromWhole(w, IsSingle, b) = 0 Then
                If b = Bits Then Value = w & "|0": Exit Function
            End If
        End If
    End If
    DcFromFloat = DcFromText(SfToText(Bits, IsSingle), Value)
End Function

' The bits of the nearest Double or Single.
Public Function DcToFloat(ByVal Value As String, ByVal IsSingle As Boolean) As String
    Dim n As String, s As Long, neg As Boolean, bits As String
    DcParts Value, n, s
    If Left$(n, 1) = "-" Then neg = True: n = Mid$(n, 2)
    If SfFromDecimal(n, -s, IsSingle, bits) <> 0 Then Exit Function
    If neg Then bits = SfNegate(bits)
    DcToFloat = bits
End Function

' Value * 10^Places as a whole number, half to even: a Currency's units (4) or a whole number (0). 0 or 6.
Public Function DcToUnits(ByVal Value As String, ByVal Places As Long, ByRef Units As String) As Long
    Dim n As String, s As Long, neg As Boolean
    DcParts Value, n, s
    If Left$(n, 1) = "-" Then neg = True: n = Mid$(n, 2)
    If n = "0" Then n = ""
    DcToUnits = WholeOfDigits(n, Places - s, neg, Units)
End Function

' A Op B (+ - * /). 0, 6 or 11.
Public Function DcArith(ByVal A As String, ByVal Op As String, ByVal B As String, ByRef Value As String) As Long
    Dim na As String, nb As String, sa As Long, sb As Long, neg As Boolean, r As String
    DcParts A, na, sa
    DcParts B, nb, sb
    Select Case Op
    Case "*"
        DcArith = DcFit(MulSigned(na, nb), sa + sb, False, Value)
    Case "/"
        If nb = "0" Then DcArith = 11: Exit Function
        neg = (Left$(na, 1) = "-") <> (Left$(nb, 1) = "-")
        na = Replace(na, "-", "") & String$(29 - sa + sb, "0")
        na = DivAbs(na, Replace(nb, "-", ""), r)
        sa = 29
        ' an exact quotient needs no zeros at its end
        Do While r = "0" And sa > 0 And Right$(na, 1) = "0" And na <> "0"
            na = Left$(na, Len(na) - 1)
            sa = sa - 1
        Loop
        If neg Then na = Negate(na)
        DcArith = DcFit(na, sa, r <> "0", Value)
    Case Else
        If Op = "-" Then nb = Negate(nb)
        DcSameScale na, sa, nb, sb
        DcArith = DcFit(AddSigned(na, nb), sa, False, Value)
    End Select
End Function

Private Sub DcSameScale(ByRef NA As String, ByRef SA As Long, ByRef NB As String, ByRef SB As Long)
    If SA < SB Then
        If NA <> "0" Then NA = NA & String$(SB - SA, "0")
        SA = SB
    ElseIf SB < SA Then
        If NB <> "0" Then NB = NB & String$(SA - SB, "0")
        SB = SA
    End If
End Sub

' -1, 0 or 1.
Public Function DcCompare(ByVal A As String, ByVal B As String) As Long
    Dim na As String, nb As String, sa As Long, sb As Long
    DcParts A, na, sa
    DcParts B, nb, sb
    DcSameScale na, sa, nb, sb
    DcCompare = CompareSigned(na, nb)
End Function

' As text (std-lib's DecToStr).
Public Function DcToText(ByVal Value As String) As String
    Dim n As String, s As Long, neg As Boolean
    DcParts Value, n, s
    If Left$(n, 1) = "-" Then neg = True: n = Mid$(n, 2)
    Do While Len(n) <= s
        n = "0" & n
    Loop
    Do While s > 0 And Right$(n, 1) = "0"
        n = Left$(n, Len(n) - 1)
        s = s - 1
    Loop
    If s > 0 Then n = Left$(n, Len(n) - s) & "." & Right$(n, s)
    If neg Then n = "-" & n
    DcToText = n
End Function

' Its 16 bytes as one whole number, the form in which the program holds it.
Public Function DcImage(ByVal Value As String) As String
    Dim n As String, s As Long, neg As Boolean, lo As String, hi As String, w As String
    DcParts Value, n, s
    If Left$(n, 1) = "-" Then neg = True: n = Mid$(n, 2)
    hi = DivAbs(n, "18446744073709551616", lo)
    w = AddSigned(MulSigned(hi, "4294967296"), CStr(s * 65536))
    If neg Then w = AddSigned(w, "2147483648")
    DcImage = AddSigned(MulSigned(lo, "18446744073709551616"), w)
End Function

' The negative number whose pattern of Size bits M is.
Private Function PatternText(ByRef M() As Long, ByVal Size As Long) As String
    Dim t() As Long
    BnSet t, 1
    BnShl t, Size
    BnSub t, M
    PatternText = "-" & BnToDecimal(t)
End Function

' The number as text, as std-lib's StrFromDouble gives it at run time: the nearest number of 15 digits (a
' Single 7), half rounded up. Here from all its digits, so the two check each other (tests/step5/TextNums).
Public Function SfToText(ByVal Bits As String, ByVal IsSingle As Boolean) As String
    Dim neg As Boolean, m() As Long, e As Long, i As Long, s As String, p As Long, x As Long, n As Long, c As String
    If Not Unpack(Bits, neg, m, e) Then Exit Function
    If BnIsZero(m) Then SfToText = "0": Exit Function
    If IsSingle Then p = 7 Else p = 15
    ' m * 2^e = m * 5^-e * 10^e
    If e >= 0 Then
        BnShl m, e
        e = 0
    Else
        For i = 1 To -e
            BnMulAddSmall m, 5, 0
        Next
    End If
    s = BnToDecimal(m)
    x = Len(s) - 1 + e
    If Len(s) > p Then
        c = Mid$(s, p + 1, 1)
        s = Left$(s, p)
        If c >= "5" Then
            i = p
            Do While i > 0
                If Mid$(s, i, 1) <> "9" Then Exit Do
                i = i - 1
            Loop
            If i = 0 Then
                s = "1"
                x = x + 1
            Else
                s = Left$(s, i - 1) & Chr$(Asc(Mid$(s, i, 1)) + 1)
            End If
        End If
    End If
    Do While Right$(s, 1) = "0"
        s = Left$(s, Len(s) - 1)
    Loop
    n = Len(s)
    If x >= p Or n - x > p + 1 Then
        If n > 1 Then s = Left$(s, 1) & "." & Mid$(s, 2)
        If x < 0 Then c = "-": x = -x Else c = "+"
        If x < 10 Then c = c & "0"
        s = s & "E" & c & CStr(x)
    ElseIf x < 0 Then
        s = "0." & String$(-x - 1, "0") & s
    ElseIf n > x + 1 Then
        s = Left$(s, x + 1) & "." & Mid$(s, x + 2)
    Else
        s = s & String$(x + 1 - n, "0")
    End If
    If neg Then s = "-" & s
    SfToText = s
End Function

Public Function SfNegate(ByVal Bits As String) As String
    Dim d As Long
    d = HexVal(Left$(Bits, 1))
    If d >= 8 Then d = d - 8 Else d = d + 8
    SfNegate = Mid$(HEXDIGITS, d + 1, 1) & Mid$(Bits, 2)
End Function

Public Function SfIsZero(ByVal Bits As String) As Boolean
    SfIsZero = (Mid$(Bits, 2) = "000000000000000" And (HexVal(Left$(Bits, 1)) And 7) = 0)
End Function

' A + B (Op "+"), A - B ("-"), A * B ("*") or A / B ("/"), rounded once to the format: 0, 6 (too large,
' or 0 / 0) or 11 (a number divided by zero).
Public Function SfArith(ByVal A As String, ByVal Op As String, ByVal B As String, ByVal IsSingle As Boolean, _
    ByRef Result As String) As Long
    Dim na As Boolean, nb As Boolean, ma() As Long, mb() As Long, ea As Long, eb As Long, e As Long
    Dim q() As Long, neg As Boolean, c As Long
    If Not Unpack(A, na, ma, ea) Then SfArith = 6: Exit Function
    If Not Unpack(B, nb, mb, eb) Then SfArith = 6: Exit Function
    Select Case Op
    Case "-", "+"
        If Op = "-" Then nb = Not nb
        If BnIsZero(ma) And BnIsZero(mb) Then
            ' +0 unless both are -0
            BnSet ma, 0
            Result = Pack(na And nb, ma, 0)
            Exit Function
        End If
        e = ea
        If eb < e Then e = eb
        BnShl ma, ea - e
        BnShl mb, eb - e
        If na = nb Then
            BnAdd ma, mb
            neg = na
        Else
            c = BnCmp(ma, mb)
            If c = 0 Then
                BnSet ma, 0
                Result = Pack(False, ma, 0)
                Exit Function
            End If
            If c > 0 Then
                BnSub ma, mb
                neg = na
            Else
                BnSub mb, ma
                BnCopy mb, ma
                neg = nb
            End If
        End If
        SfArith = ToFloat(neg, ma, e, False, IsSingle, Result)
    Case "*"
        BnMul ma, mb, q
        SfArith = ToFloat(na Xor nb, q, ea + eb, False, IsSingle, Result)
    Case "/"
        SfArith = Ratio(na Xor nb, ma, mb, ea - eb, IsSingle, Result)
    End Select
End Function

' A ^ B, always the nearest Double (vb6-lang/01-language.md "Exponent ^"): 0, 5 (0 to a negative power, a number
' below 0 to a power that is not whole) or 6 (too large). The run time's is std-lib's MathCore.Power, made
' another way; both give the nearest Double, so the same bits.
Public Function SfPower(ByVal A As String, ByVal B As String, ByRef Result As String) As Long
    Dim na As Boolean, nb As Boolean, f() As Long, g() As Long, e As Long, h As Long, neg As Boolean, up As Boolean
    Dim r() As Long, q() As Long, i As Long, n As Long, p As Long, lo As String, hi As String, c As Long
    Dim fx() As Long, ex As Long, gy() As Long, hy As Long
    If Not Unpack(A, na, f, e) Then SfPower = 6: Exit Function
    If Not Unpack(B, nb, g, h) Then SfPower = 6: Exit Function
    If BnIsZero(g) Then BnSet r, 1: Result = Pack(False, r, 0): Exit Function
    If BnIsZero(f) Then
        If nb Then SfPower = 5
        Result = "0000000000000000"
        Exit Function
    End If
    ' A = +-f * 2^e and B = +-g * 2^h, f and g odd
    Do While (f(0) And 1) = 0
        BnShr f, 1
        e = e + 1
    Loop
    Do While (g(0) And 1) = 0
        BnShr g, 1
        h = h + 1
    Loop
    If na Then
        If h < 0 Then SfPower = 5: Exit Function
        neg = (h = 0)
    End If
    n = BnBitLen(f)
    If n = 1 And e = 0 Then Result = Pack(neg, f, 0): Exit Function
    up = (e + n - 1 >= 0) <> nb         ' the result is above 1
    If BnBitLen(g) + h > 63 Then
        ' |B| >= 2^63, and |ln A| > 2^-54
        If up Then SfPower = 6
        Result = "0000000000000000"
        Exit Function
    End If
    BnCopy f, fx: ex = e
    BnCopy g, gy: hy = h
    ' the powers that are whole numbers * 2^n, exactly: they can lie halfway between two Doubles
    Do While h < 0
        If (e And 1) <> 0 Then Exit Do
        If Not BnRoot(f, r) Then Exit Do
        BnCopy r, f
        e = e \ 2
        h = h + 1
    Loop
    If h >= 0 And (BnBitLen(f) = 1 Or Not nb) Then
        n = BnBitLen(g) + h
        If BnBitLen(f) = 1 And n > 12 Then
            If up Then SfPower = 6
            Result = "0000000000000000"
            Exit Function
        ElseIf n <= 12 Then
            n = g(0) * Pow2(h)
            If BnBitLen(f) = 1 Or n < 40 Then
                BnSet r, 1
                If BnBitLen(f) > 1 Then
                    For i = 1 To n
                        BnMul r, f, q
                        BnCopy q, r
                    Next
                End If
                If nb Then n = -n
                SfPower = ToFloat(neg, r, e * n, False, False, Result)
                If SfPower = 0 Then If SfIsZero(Result) Then Result = "0000000000000000"
                Exit Function
            End If
        End If
    End If
    ' with p bits after the point, more until both ends of what is known give the same Double
    n = BnBitLen(gy) + hy
    If n < 0 Then n = 0
    p = 150 + n
    Do
        If Not PowerFixed(fx, ex, gy, hy, up, p, r, e) Then
            If up Then SfPower = 6
            Result = "0000000000000000"
            Exit Function
        End If
        ' r is less than 2^(n + 24) off
        BnSet g, 1
        BnShl g, n + 24
        BnCopy r, f
        BnSub f, g
        BnAdd r, g
        c = ToFloat(neg, f, e, True, False, lo)
        SfPower = ToFloat(neg, r, e, True, False, hi)
        If c = SfPower And (c <> 0 Or lo = hi) Then Exit Do
        p = p * 2
    Loop
    Result = hi
    If c = 0 Then If SfIsZero(hi) Then Result = "0000000000000000"
End Function

' (F * 2^E) ^ (G * 2^H) or, unless Up, its reciprocal's side below 1, as R * 2^RE with P bits after the point of a
' number from 1 up to 2. False when it is far too large or too small.
Private Function PowerFixed(ByRef F() As Long, ByVal E As Long, ByRef G() As Long, ByVal H As Long, ByVal Up As Boolean, _
    ByVal P As Long, ByRef R() As Long, ByRef RE As Long) As Boolean
    Dim ln2() As Long, v() As Long, u() As Long, d() As Long, t() As Long, w() As Long, q() As Long, k As Long, i As Long, below As Boolean
    ' F * 2^E = m * 2^k, m from 0.75 up to 1.5: ln m = 2 * atanh((m - 1) / (m + 1))
    k = E + BnBitLen(F) - 1
    i = BnBitLen(F) - 1
    If i > 0 Then If BnBit(F, i - 1) <> 0 Then k = k + 1: i = i + 1
    BnSet d, 1
    BnShl d, i
    BnCopy F, u
    BnAdd u, d
    below = BnCmp(F, d) < 0
    If below Then BnSub d, F: BnCopy d, t Else BnCopy F, t: BnSub t, d
    BnAtanh2 t, u, P, v
    If k <> 0 Then
        BnSet d, 1
        BnSet u, 3
        BnAtanh2 d, u, P, ln2
        BnCopy ln2, t
        BnMulAddSmall t, Abs(k), 0
        If below = (k > 0) Then
            BnSub t, v
        Else
            BnAdd t, v
        End If
        BnCopy t, v
    End If
    ' |ln| * G * 2^H
    BnMul v, G, u
    If H >= 0 Then BnShl u, H Else BnShr u, -H
    If BnBitLen(u) > P + 11 Then Exit Function
    BnSet d, 1
    BnSet w, 3
    BnAtanh2 d, w, P, ln2
    BnDivMod u, ln2, q, w
    k = q(0)
    If UBound(q) > 0 Then Exit Function
    If Not Up Then
        k = -k
        If Not BnIsZero(w) Then
            k = k - 1
            BnCopy ln2, d
            BnSub d, w
            BnCopy d, w
        End If
    End If
    ' e^w
    BnSet R, 1
    BnShl R, P
    BnCopy R, t
    i = 0
    Do
        i = i + 1
        BnMul t, w, u
        BnShr u, P
        k = k + BnDivSmall(u, i) * 0
        If BnIsZero(u) Then Exit Do
        BnAdd R, u
        BnCopy u, t
    Loop
    RE = k - P
    PowerFixed = True
End Function

' R = 2 * atanh(N / D) = 2 * (x + x^3 / 3 + x^5 / 5 ...) in units of 2^-P.
Private Sub BnAtanh2(ByRef N() As Long, ByRef D() As Long, ByVal P As Long, ByRef R() As Long)
    Dim a() As Long, x() As Long, s() As Long, t() As Long, q() As Long, rm() As Long, i As Long, k As Long
    BnCopy N, a
    BnShl a, P
    BnDivMod a, D, x, rm
    BnMul x, x, s
    BnShr s, P
    BnCopy x, t
    BnCopy x, R
    BnShl R, 1
    k = 1
    Do
        BnMul t, s, q
        BnShr q, P
        BnCopy q, t
        k = k + 2
        BnShl q, 1
        i = BnDivSmall(q, k)
        If BnIsZero(q) Then Exit Do
        BnAdd R, q
    Loop
End Sub

' R = the square root of A when that is a whole number.
Private Function BnRoot(ByRef A() As Long, ByRef R() As Long) As Boolean
    Dim b As Long, i As Long, t() As Long, sq() As Long
    BnSet R, 0
    For b = (BnBitLen(A) + 1) \ 2 - 1 To 0 Step -1
        BnSet t, 1
        BnShl t, b
        BnAdd t, R
        BnMul t, t, sq
        i = BnCmp(sq, A)
        If i <= 0 Then BnCopy t, R
        If i = 0 Then BnRoot = True: Exit Function
    Next
End Function

' M / D * 2^E as a Double or Single, rounded once. 0, 6 or 11.
Private Function Ratio(ByVal Neg As Boolean, ByRef M() As Long, ByRef D() As Long, ByVal E As Long, ByVal IsSingle As Boolean, _
    ByRef Result As String) As Long
    Dim q() As Long, rm() As Long, s As Long
    If BnIsZero(D) Then
        If BnIsZero(M) Then Ratio = 6 Else Ratio = 11
        Exit Function
    End If
    If BnIsZero(M) Then
        Result = Pack(Neg, M, 0)
        Exit Function
    End If
    s = BnBitLen(D) - BnBitLen(M) + 56
    If s < 0 Then s = 0
    BnShl M, s
    BnDivMod M, D, q, rm
    Ratio = ToFloat(Neg, q, E - s, Not BnIsZero(rm), IsSingle, Result)
End Function

' A * B or A / B as a Double, one or both a Currency (ACy, BCy: its units of 1/10000; else a Double's
' bits), rounded once from the exact result (Runtime.CurDiv). 0, 6 or 11.
Public Function CyFloatArith(ByVal A As String, ByVal ACy As Boolean, ByVal Op As String, ByVal B As String, _
    ByVal BCy As Boolean, ByRef Result As String) As Long
    Dim na As Boolean, nb As Boolean, ma() As Long, mb() As Long, ea As Long, eb As Long, q() As Long
    If Not CyParts(A, ACy, na, ma, ea) Then CyFloatArith = 6: Exit Function
    If Not CyParts(B, BCy, nb, mb, eb) Then CyFloatArith = 6: Exit Function
    If Op = "*" Then
        BnMul ma, mb, q
        BnSet mb, 1
        If ACy Then BnMulAddSmall mb, 10000, 0
        If BCy Then BnMulAddSmall mb, 10000, 0
        CyFloatArith = Ratio(na Xor nb, q, mb, ea + eb, False, Result)
    Else
        If ACy Then BnMulAddSmall mb, 10000, 0
        If BCy Then BnMulAddSmall ma, 10000, 0
        CyFloatArith = Ratio(na Xor nb, ma, mb, ea - eb, False, Result)
    End If
End Function

Private Function CyParts(ByVal V As String, ByVal IsCy As Boolean, ByRef Neg As Boolean, ByRef M() As Long, ByRef E As Long) As Boolean
    If IsCy Then
        If Left$(V, 1) = "-" Then Neg = True: V = Mid$(V, 2)
        BnFromDecimal V, M
        CyParts = True
    Else
        CyParts = Unpack(V, Neg, M, E)
    End If
End Function

' -1, 0 or 1 as A is less than, equal to or greater than B (-0 equals 0; an infinity is beyond every
' number of its sign; no Sf function makes a NaN, and one is ordered as the infinity of its sign).
Public Function SfCompare(ByVal A As String, ByVal B As String) As Long
    Dim na As Boolean, nb As Boolean, ma() As Long, mb() As Long, ea As Long, eb As Long, e As Long, c As Long
    Dim fa As Boolean, fb As Boolean, ra As Long, rb As Long
    fa = Unpack(A, na, ma, ea)
    fb = Unpack(B, nb, mb, eb)
    If Not (fa And fb) Then
        ' 0 for a number, -1 or 1 for an infinity
        If Not fa Then
            ra = 1
            If na Then ra = -1
        End If
        If Not fb Then
            rb = 1
            If nb Then rb = -1
        End If
        If ra < rb Then
            SfCompare = -1
        ElseIf ra > rb Then
            SfCompare = 1
        End If
        Exit Function
    End If
    If BnIsZero(ma) Then na = False
    If BnIsZero(mb) Then nb = False
    If na <> nb Then
        If na Then SfCompare = -1 Else SfCompare = 1
        Exit Function
    End If
    e = ea
    If eb < e Then e = eb
    BnShl ma, ea - e
    BnShl mb, eb - e
    c = BnCmp(ma, mb)
    If na Then c = -c
    SfCompare = c
End Function
