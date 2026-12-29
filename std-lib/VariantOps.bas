Attribute VB_Name = "VariantOps"
' The operators on Variants (compiler/DESIGN.md "Variants"): VB6's rules, measured in
' vb6-lang/measure/m106-variant-operators and m107-variant-flow, with LongLong between Long and Double. L, R and V are
' the addresses of the operands, Out that of a Variant that holds nothing.
Option Explicit

Private Const VT_EMPTY As Long = 0
Private Const VT_NULL As Long = 1
Private Const VT_INTEGER As Long = 2
Private Const VT_LONG As Long = 3
Private Const VT_SINGLE As Long = 4
Private Const VT_DOUBLE As Long = 5
Private Const VT_CURRENCY As Long = 6
Private Const VT_DATE As Long = 7
Private Const VT_STRING As Long = 8
Private Const VT_OBJECT As Long = 9
Private Const VT_ERROR As Long = 10
Private Const VT_BOOLEAN As Long = 11
Private Const VT_DECIMAL As Long = 14
Private Const VT_BYTE As Long = 17
Private Const VT_LONGLONG As Long = 20
Private Const VT_LONG128 As Long = 128

' The numbers of the operators (CodeGen.VariantOperator).
' (Decimals.DecVariants knows 1 to 4 too.)
Private Const OP_ADD As Long = 1
Private Const OP_SUB As Long = 2
Private Const OP_MUL As Long = 3
Private Const OP_DIV As Long = 4
Private Const OP_IDIV As Long = 5
Private Const OP_MOD As Long = 6
Private Const OP_POW As Long = 7
Private Const OP_CAT As Long = 8
Private Const OP_LIKE As Long = 9
Private Const OP_AND As Long = 10
Private Const OP_OR As Long = 11
Private Const OP_XOR As Long = 12
Private Const OP_EQV As Long = 13
Private Const OP_IMP As Long = 14
Private Const OP_NEG As Long = 15
Private Const OP_NOT As Long = 16

Private Const MAXLL As LongLong = 9223372036854775807^
Private Const MINLL As LongLong = -9223372036854775807^ - 1
Private Const MAXCUR As LongLong = 922337203685477^     ' the largest whole number a Currency holds

' Room for a Variant of a procedure here.
Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

' Room for the program's Err (Runtime.ErrSave).
Private Type ErrBox
    A As Box
    B As Box
End Type

Private Function VtOf(ByVal V As LongLong) As Long
    VtOf = MemInteger(V)
End Function

' ---------------------------------------------------------------- reading operands

' A whole number, a Boolean or Empty.
Private Function IsWhole(ByVal T As Long) As Boolean
    IsWhole = (T = VT_LONG Or T = VT_INTEGER Or T = VT_LONGLONG Or T = VT_BYTE Or T = VT_BOOLEAN Or T = VT_EMPTY)
End Function

' The same with a Long128.
Private Function IsAnyWhole(ByVal T As Long) As Boolean
    IsAnyWhole = (T = VT_LONG128) Or IsWhole(T)
End Function

Public Function WholeAt(ByVal V As LongLong) As LongLong
    Select Case VtOf(V)
    Case VT_LONG: WholeAt = MemLong(V + 8)
    Case VT_INTEGER, VT_BOOLEAN: WholeAt = MemInteger(V + 8)
    Case VT_LONGLONG: WholeAt = MemLongLong(V + 8)
    Case VT_BYTE: WholeAt = MemByte(V + 8)
    Case VT_LONG128: WholeAt = MemLong128(V + 8)          ' (error 6 when it is too large)
    End Select
End Function

' A number (not a String) as a Double.
Public Function DoubleOf(ByVal V As LongLong) As Double
    Dim d As Double, f As Single
    Select Case VtOf(V)
    Case VT_DOUBLE, VT_DATE
        MemLongLong(VarPtr(d)) = MemLongLong(V + 8)
        DoubleOf = d
    Case VT_SINGLE
        MemLong(VarPtr(f)) = MemLong(V + 8)
        DoubleOf = f
    Case VT_CURRENCY: DoubleOf = CurToDouble(MemLongLong(V + 8))
    Case VT_DECIMAL, VT_LONG128: DoubleOf = VarToDouble(V, False, 0)
    Case Else: DoubleOf = WholeAt(V)
    End Select
End Function

' Error 13 for a Variant that takes no part in calculations: an Error value, an array.
Public Sub NeedValue(ByVal T As Long)
    If T <= VT_OBJECT Then Exit Sub
    If T <> VT_BOOLEAN And T <> VT_BYTE And T <> VT_LONGLONG And T <> VT_DECIMAL And T <> VT_LONG128 Then RaiseNumber 13
End Sub

' V as a number: text becomes a Double in Tmp, beside a number of type Beside a Decimal or Currency when that is one. Beside
' a Date the text may be a date: its Double.
Public Function NumberIn(ByVal V As LongLong, ByVal Tmp As LongLong, ByVal Beside As Long) As LongLong
    Dim n As LongLong, secs As LongLong
    NumberIn = V
    If VtOf(V) <> VT_STRING Then Exit Function
    If Beside = VT_DATE Then
        If DateRead(MemLongLong(V + 8), n, secs) Then
            PutDouble Tmp, DateMake(n, secs)
            NumberIn = Tmp
            Exit Function
        End If
    End If
    If Beside = VT_DECIMAL Then
        PutDecimal Tmp, DecFromText(MemLongLong(V + 8))
        NumberIn = Tmp
        Exit Function
    End If
    If Beside = VT_CURRENCY Then
        n = StrToCurrency(MemLongLong(V + 8))
        MemLongLong(Tmp) = VT_CURRENCY
    Else
        n = StrToDouble(MemLongLong(V + 8), False)
        MemLongLong(Tmp) = VT_DOUBLE
    End If
    MemLongLong(Tmp + 8) = n
    NumberIn = Tmp
End Function

' ---------------------------------------------------------------- writing results

Private Sub PutBoolean(ByVal Out As LongLong, ByVal B As Boolean)
    MemLongLong(Out) = VT_BOOLEAN
    MemLongLong(Out + 8) = 0
    If B Then MemInteger(Out + 8) = -1
End Sub

' N as type T or, when T cannot hold it, the next wider type.
Public Sub PutWhole(ByVal Out As LongLong, ByVal N As LongLong, ByVal T As Long)
    If T = VT_BYTE Then If N < 0 Or N > 255 Then T = VT_INTEGER
    If T = VT_INTEGER Then If N < -32768 Or N > 32767 Then T = VT_LONG
    If T = VT_LONG Then If N < -2147483648^ Or N > 2147483647^ Then T = VT_LONGLONG
    MemLongLong(Out) = T
    MemLongLong(Out + 8) = N
End Sub

Public Sub PutDouble(ByVal Out As LongLong, ByVal D As Double)
    MemLongLong(Out) = VT_DOUBLE
    MemLongLong(Out + 8) = MemLongLong(VarPtr(D))
End Sub

' D as a Single, or as the Double it is when it is beyond the Singles.
Public Sub PutSingle(ByVal Out As LongLong, ByVal D As Double)
    Dim f As Single
    If Abs(D) >= 3.4028235677973366E+38 Then PutDouble Out, D: Exit Sub
    f = D
    MemLongLong(Out) = VT_SINGLE
    MemLongLong(Out + 8) = 0
    MemLong(Out + 8) = MemLong(VarPtr(f))
End Sub

' D as a Date, or as the Double it is when it is outside the Dates.
Public Sub PutDate(ByVal Out As LongLong, ByVal D As Double)
    PutDouble Out, D
    If DateInRange(D) Then MemLongLong(Out) = VT_DATE
End Sub

Public Sub PutCurrency(ByVal Out As LongLong, ByVal Units As LongLong)
    MemLongLong(Out) = VT_CURRENCY
    MemLongLong(Out + 8) = Units
End Sub

Public Sub PutDecimal(ByVal Out As LongLong, ByVal D As Decimal)
    MemLongLong(Out) = MemLongLong(VarPtr(D)) + VT_DECIMAL
    MemLongLong(Out + 8) = MemLongLong(VarPtr(D) + 8)
End Sub

' What * and / make of text beside a number of type T: a Double, but a Decimal beside a Decimal.
Private Function BesideOf(ByVal T As Long) As Long
    If T = VT_DECIMAL Then BesideOf = T
End Function

' ---------------------------------------------------------------- + - * /

' The type of a calculation with two whole numbers: the wider one's; Empty takes the other's, a Boolean counts as
' an Integer.
Private Function WholeType(ByVal A As Long, ByVal B As Long) As Long
    If A = VT_BOOLEAN Then A = VT_INTEGER
    If B = VT_BOOLEAN Then B = VT_INTEGER
    If A = B Then
        WholeType = A
        If A = VT_EMPTY Then WholeType = VT_INTEGER
    ElseIf A = VT_EMPTY Then
        WholeType = B
    ElseIf B = VT_EMPTY Then
        WholeType = A
    ElseIf A = VT_LONGLONG Or B = VT_LONGLONG Then
        WholeType = VT_LONGLONG
    ElseIf A = VT_LONG Or B = VT_LONG Then
        WholeType = VT_LONG
    Else
        WholeType = VT_INTEGER
    End If
End Function

' Whether a Single beside a number of type T stays a Single.
Private Function KeepsSingle(ByVal T As Long) As Boolean
    KeepsSingle = Not (T = VT_LONG Or T = VT_LONGLONG Or T = VT_LONG128 Or T = VT_DOUBLE Or T = VT_DATE)
End Function

' A * B passes the LongLongs.
Private Function MulTooLarge(ByVal A As LongLong, ByVal B As LongLong) As Boolean
    If A >= -2147483648^ And A <= 2147483647^ And B >= -2147483648^ And B <= 2147483647^ Then Exit Function
    If A = 0 Or B = 0 Then Exit Function
    If B = -1 Then
        MulTooLarge = (A = MINLL)
    ElseIf B > 0 Then
        MulTooLarge = A > MAXLL \ B Or A < MINLL \ B
    Else
        MulTooLarge = A < MAXLL \ B Or A > MINLL \ B
    End If
End Function

' + - * of two whole numbers, whose calculation has type T.
Private Sub WholeArith(ByVal Op As Long, ByVal Out As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal T As Long)
    Dim x As Double, y As Double
    If T = VT_LONGLONG Then
        ' past the LongLongs the result is a Double
        x = A
        y = B
        Select Case Op
        Case OP_ADD
            If B >= 0 Then
                If A > MAXLL - B Then PutDouble Out, x + y: Exit Sub
            ElseIf A < MINLL - B Then
                PutDouble Out, x + y: Exit Sub
            End If
        Case OP_SUB
            If B >= 0 Then
                If A < MINLL + B Then PutDouble Out, x - y: Exit Sub
            ElseIf A > MAXLL + B Then
                PutDouble Out, x - y: Exit Sub
            End If
        Case Else
            If MulTooLarge(A, B) Then PutDouble Out, x * y: Exit Sub
        End Select
    End If
    Select Case Op
    Case OP_ADD: PutWhole Out, A + B, T
    Case OP_SUB: PutWhole Out, A - B, T
    Case Else: PutWhole Out, A * B, T
    End Select
End Sub

' + - * / of two numbers of which one is a Decimal: a Decimal.
Private Sub DecimalArith(ByVal Op As Long, ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    If VtOf(L) <> VT_DECIMAL Then PutDecimal VarPtr(a), VarToDecimal(L, 0): L = VarPtr(a)
    If VtOf(R) <> VT_DECIMAL Then PutDecimal VarPtr(b), VarToDecimal(R, 0): R = VarPtr(b)
    DecVariants Op, Out, L, R
End Sub

' + - * of two numbers (no text, no Null).
Private Sub NumberArith(ByVal Op As Long, ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim tl As Long, tr As Long, x As Double, y As Double
    tl = VtOf(L)
    tr = VtOf(R)
    If IsWhole(tl) And IsWhole(tr) Then
        WholeArith Op, Out, WholeAt(L), WholeAt(R), WholeType(tl, tr)
        Exit Sub
    End If
    If IsAnyWhole(tl) And IsAnyWhole(tr) Then
        L128Variant Op, Out, VarToLong128(L, 0), VarToLong128(R, 0)
        Exit Sub
    End If
    If tl = VT_DECIMAL Or tr = VT_DECIMAL Then DecimalArith Op, Out, L, R: Exit Sub
    If (tl = VT_DATE Or tr = VT_DATE) And Op <> OP_MUL Then
        ' a Date, but the days between two Dates
        If Op = OP_ADD Then
            PutDate Out, DoubleOf(L) + DoubleOf(R)
        ElseIf tl = tr Then
            PutDouble Out, DoubleOf(L) - DoubleOf(R)
        Else
            PutDate Out, DoubleOf(L) - DoubleOf(R)
        End If
        Exit Sub
    End If
    If tl = VT_CURRENCY Or tr = VT_CURRENCY Then
        If Op = OP_MUL Then
            If tl <> VT_CURRENCY Then CurrencyTimes Out, MemLongLong(R + 8), L Else CurrencyTimes Out, MemLongLong(L + 8), R
        ElseIf Op = OP_ADD Then
            PutCurrency Out, VarToCurrency(L, 0) + VarToCurrency(R, 0)
        Else
            PutCurrency Out, VarToCurrency(L, 0) - VarToCurrency(R, 0)
        End If
        Exit Sub
    End If
    x = DoubleOf(L)
    y = DoubleOf(R)
    Select Case Op
    Case OP_ADD: x = x + y
    Case OP_SUB: x = x - y
    Case Else: x = x * y
    End Select
    If KeepsSingle(tl) And KeepsSingle(tr) Then PutSingle Out, x Else PutDouble Out, x
End Sub

' A Currency times V: a Currency with a whole number or a Currency, else a Double.
Private Sub CurrencyTimes(ByVal Out As LongLong, ByVal Units As LongLong, ByVal V As LongLong)
    Select Case VtOf(V)
    Case VT_CURRENCY: PutCurrency Out, CurMul(Units, MemLongLong(V + 8))
    Case VT_SINGLE, VT_DOUBLE, VT_DATE: PutDouble Out, CurMulDouble(Units, DoubleOf(V))
    Case Else: PutCurrency Out, Units * WholeAt(V)
    End Select
End Sub

Public Sub VarAdd(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim tl As Long, tr As Long, a As Box, b As Box, s As LongLong, x As Double, y As Double
    tl = VtOf(L)
    tr = VtOf(R)
    If tl = VT_DOUBLE And tr = VT_DOUBLE Then
        MemLongLong(VarPtr(x)) = MemLongLong(L + 8)
        MemLongLong(VarPtr(y)) = MemLongLong(R + 8)
        PutDouble Out, x + y
        Exit Sub
    End If
    If tl = VT_DECIMAL And tr = VT_DECIMAL Then DecVariants OP_ADD, Out, L, R: Exit Sub
    If tl = VT_OBJECT Or tr = VT_OBJECT Then ObjectVarAdd Out, L, R: Exit Sub
    NeedValue tl
    NeedValue tr
    If tl = VT_NULL Or tr = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    If tl = VT_STRING Or tr = VT_STRING Then
        If tl = VT_EMPTY Then VarCopy Out, R: Exit Sub
        If tr = VT_EMPTY Then VarCopy Out, L: Exit Sub
        If tl = tr Then
            s = StrConcat(MemLongLong(L + 8), MemLongLong(R + 8))
            MemLongLong(Out) = VT_STRING
            MemLongLong(Out + 8) = s
            Exit Sub
        End If
        L = NumberIn(L, VarPtr(a), tr)
        R = NumberIn(R, VarPtr(b), tl)
    End If
    NumberArith OP_ADD, Out, L, R
End Sub

Private Function NoDate(ByVal T As Long) As Long
    If T <> VT_DATE Then NoDate = T
End Function

Public Sub VarSub(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim tl As Long, tr As Long, a As Box, b As Box, x As Double, y As Double
    tl = VtOf(L)
    tr = VtOf(R)
    If tl = VT_DOUBLE And tr = VT_DOUBLE Then
        MemLongLong(VarPtr(x)) = MemLongLong(L + 8)
        MemLongLong(VarPtr(y)) = MemLongLong(R + 8)
        PutDouble Out, x - y
        Exit Sub
    End If
    If tl = VT_DECIMAL And tr = VT_DECIMAL Then DecVariants OP_SUB, Out, L, R: Exit Sub
    If tl = VT_OBJECT Or tr = VT_OBJECT Then ObjectVarSub Out, L, R: Exit Sub
    NeedValue tl
    NeedValue tr
    ' (text is a number here beside a Date too: as typed operands)
    If tl = VT_STRING Then L = NumberIn(L, VarPtr(a), NoDate(tr))
    If tr = VT_STRING Then R = NumberIn(R, VarPtr(b), NoDate(tl))
    If tl = VT_NULL Or tr = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    NumberArith OP_SUB, Out, L, R
End Sub

Public Sub VarMul(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim tl As Long, tr As Long, a As Box, b As Box, x As Double, y As Double
    tl = VtOf(L)
    tr = VtOf(R)
    If tl = VT_DOUBLE And tr = VT_DOUBLE Then
        MemLongLong(VarPtr(x)) = MemLongLong(L + 8)
        MemLongLong(VarPtr(y)) = MemLongLong(R + 8)
        PutDouble Out, x * y
        Exit Sub
    End If
    If tl = VT_DECIMAL And tr = VT_DECIMAL Then DecVariants OP_MUL, Out, L, R: Exit Sub
    If tl = VT_OBJECT Or tr = VT_OBJECT Then ObjectVarMul Out, L, R: Exit Sub
    NeedValue tl
    NeedValue tr
    If tl = VT_STRING Then L = NumberIn(L, VarPtr(a), BesideOf(tr))
    If tr = VT_STRING Then R = NumberIn(R, VarPtr(b), BesideOf(tl))
    If tl = VT_NULL Or tr = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    NumberArith OP_MUL, Out, L, R
End Sub

' L / R: a Single when both fit one, else a Double. A number / 0 is error 11, 0 / 0 error 6, as for typed operands.
Public Sub VarDiv(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim tl As Long, tr As Long, a As Box, b As Box, x As Double, y As Double
    tl = VtOf(L)
    tr = VtOf(R)
    If tl = VT_OBJECT Or tr = VT_OBJECT Then ObjectVarDiv Out, L, R: Exit Sub
    NeedValue tl
    NeedValue tr
    If tl = VT_STRING Then L = NumberIn(L, VarPtr(a), BesideOf(tr)): tl = VtOf(L)
    If tr = VT_STRING Then R = NumberIn(R, VarPtr(b), BesideOf(tl)): tr = VtOf(R)
    If tl = VT_NULL Or tr = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    If tl = VT_DECIMAL Or tr = VT_DECIMAL Then DecimalArith OP_DIV, Out, L, R: Exit Sub
    x = DoubleOf(L)
    y = DoubleOf(R)
    If y = 0 Then
        If x = 0 Then RaiseNumber 6 Else RaiseNumber 11
    End If
    If tl = VT_CURRENCY Then
        If tr = VT_CURRENCY Then
            x = CurDiv(MemLongLong(L + 8), MemLongLong(R + 8))
        Else
            x = CurOverDouble(MemLongLong(L + 8), y)
        End If
    ElseIf tr = VT_CURRENCY Then
        x = DoubleOverCur(x, MemLongLong(R + 8))
    Else
        x = x / y
        If (tl = VT_SINGLE Or tr = VT_SINGLE) And KeepsSingle(tl) And KeepsSingle(tr) Then PutSingle Out, x: Exit Sub
    End If
    PutDouble Out, x
End Sub

Public Sub VarPow(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim tl As Long, tr As Long, a As Box, b As Box
    tl = VtOf(L)
    tr = VtOf(R)
    If tl = VT_OBJECT Or tr = VT_OBJECT Then ObjectVarPow Out, L, R: Exit Sub
    NeedValue tl
    NeedValue tr
    If tl = VT_STRING Then L = NumberIn(L, VarPtr(a), 0)
    If tr = VT_STRING Then R = NumberIn(R, VarPtr(b), 0)
    If tl = VT_NULL Or tr = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    PutDouble Out, Power(DoubleOf(L), DoubleOf(R))
End Sub

' ---------------------------------------------------------------- \ Mod and the logical operators

' V as a whole number N. Gives its type: Byte, Integer (Empty too), Boolean, Long or LongLong; a number with a fraction
' and text are rounded to a Long, or a LongLong when they are too large; "True" and "False" are Booleans. Null: VT_NULL.
Private Function WholeOf(ByVal V As LongLong, ByRef N As LongLong) As Long
    Dim t As Long, w As Long
    t = VtOf(V)
    N = 0
    Select Case t
    Case VT_LONG, VT_INTEGER, VT_LONGLONG, VT_BYTE, VT_BOOLEAN
        N = WholeAt(V)
        WholeOf = t
        Exit Function
    Case VT_NULL
        WholeOf = t
        Exit Function
    Case VT_EMPTY
        WholeOf = VT_INTEGER
        Exit Function
    Case VT_SINGLE, VT_DOUBLE, VT_DATE: N = DoubleOf(V)
    Case VT_CURRENCY: N = CurToWhole(MemLongLong(V + 8))
    Case VT_DECIMAL: N = VarToWhole(V, 64, 0)
    Case VT_STRING
        w = BooleanWord(MemLongLong(V + 8))
        If w <> 0 Then
            If w = 1 Then N = -1
            WholeOf = VT_BOOLEAN
            Exit Function
        End If
        N = StrToInteger(MemLongLong(V + 8), 64)
    Case Else: RaiseNumber 13
    End Select
    If N < -2147483648^ Or N > 2147483647^ Then WholeOf = VT_LONGLONG Else WholeOf = VT_LONG
End Function

Public Sub VarIdiv(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    DivideWhole OP_IDIV, Out, L, R
End Sub

Public Sub VarMod(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    DivideWhole OP_MOD, Out, L, R
End Sub

' V as a Long128 N, as WholeOf reads it; False for Null.
Private Function BigOf(ByVal V As LongLong, ByRef N As Long128) As Boolean
    Dim w As Long
    If VtOf(V) = VT_NULL Then Exit Function
    BigOf = True
    If VtOf(V) = VT_STRING Then
        w = BooleanWord(MemLongLong(V + 8))
        If w <> 0 Then
            If w = 1 Then N = -1
            Exit Function
        End If
    End If
    N = VarToLong128(V, 0)
End Function

' \ Mod And Or Xor Eqv Imp where one operand is a Long128.
Private Sub BigWhole(ByVal Op As Long, ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Long128, b As Long128, known As Boolean, both As Boolean
    known = BigOf(L, a)
    both = BigOf(R, b)
    If Op = OP_IMP Then
        a = Not a
        Op = OP_OR
    End If
    If Not (known And both) Then
        ' (one is Null: False And Null is False, True Or Null is True)
        If both Then a = b
        If (Op = OP_AND And a = 0) Or (Op = OP_OR And a <> 0) Then PutLong128 Out, a Else MemLongLong(Out) = VT_NULL
        Exit Sub
    End If
    Select Case Op
    Case OP_IDIV: a = a \ b
    Case OP_MOD: a = a Mod b
    Case OP_AND: a = a And b
    Case OP_OR: a = a Or b
    Case OP_XOR: a = a Xor b
    Case Else: a = a Eqv b
    End Select
    PutLong128 Out, a
End Sub

Private Sub DivideWhole(ByVal Op As Long, ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim tl As Long, tr As Long, a As LongLong, b As LongLong
    If VtOf(L) = VT_OBJECT Or VtOf(R) = VT_OBJECT Then ObjectDivideWhole Op, Out, L, R: Exit Sub
    If VtOf(L) = VT_LONG128 Or VtOf(R) = VT_LONG128 Then BigWhole Op, Out, L, R: Exit Sub
    tl = WholeOf(L, a)
    tr = WholeOf(R, b)
    If tl = VT_NULL Or tr = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    If Op = OP_IDIV Then a = a \ b Else a = a Mod b
    PutWhole Out, a, WholeType(tl, tr)
End Sub

' And Or Xor Eqv Imp. Null is "not known": False And Null is False, True Or Null is True, otherwise Null.
Public Sub VarLogic(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong, ByVal Op As Long)
    Dim tl As Long, tr As Long, a As LongLong, b As LongLong, t As Long
    If VtOf(L) = VT_OBJECT Or VtOf(R) = VT_OBJECT Then ObjectVarLogic Op, Out, L, R: Exit Sub
    If VtOf(L) = VT_LONG128 Or VtOf(R) = VT_LONG128 Then BigWhole Op, Out, L, R: Exit Sub
    tl = WholeOf(L, a)
    tr = WholeOf(R, b)
    If Op = OP_IMP Then
        ' (Not L) Or R
        If tl <> VT_NULL Then a = Not a
        Op = OP_OR
    End If
    If tl = VT_NULL Or tr = VT_NULL Then
        t = tl
        If tl = VT_NULL Then a = b: t = tr
        If t = VT_BYTE Then a = a And 255
        If t = VT_NULL Or Op = OP_XOR Or Op = OP_EQV Or (Op = OP_AND) <> (a = 0) Then t = VT_NULL: a = 0
    Else
        If tl = tr Then t = tl Else t = WholeType(tl, tr)
        Select Case Op
        Case OP_AND: a = a And b
        Case OP_OR: a = a Or b
        Case OP_XOR: a = a Xor b
        Case Else: a = a Eqv b
        End Select
        If t = VT_BYTE Then a = a And 255
    End If
    MemLongLong(Out) = t
    MemLongLong(Out + 8) = a
End Sub

Public Sub VarNot(ByVal Out As LongLong, ByVal V As LongLong)
    Dim t As Long, n As LongLong
    If VtOf(V) = VT_OBJECT Then ObjectVarNot Out, V: Exit Sub
    If VtOf(V) = VT_LONG128 Then PutLong128 Out, Not MemLong128(V + 8): Exit Sub
    t = WholeOf(V, n)
    If t <> VT_NULL Then n = Not n
    If t = VT_BYTE Then n = n And 255
    MemLongLong(Out) = t
    MemLongLong(Out + 8) = n
End Sub

Public Sub VarNeg(ByVal Out As LongLong, ByVal V As LongLong)
    Dim t As Long, n As LongLong, a As Box
    t = VtOf(V)
    If t = VT_OBJECT Then ObjectVarNeg Out, V: Exit Sub
    NeedValue t
    If t = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    If t = VT_STRING Then V = NumberIn(V, VarPtr(a), 0): t = VT_DOUBLE
    Select Case t
    Case VT_DOUBLE: PutDouble Out, -DoubleOf(V)
    Case VT_DATE: PutDate Out, -DoubleOf(V)
    Case VT_SINGLE: PutSingle Out, -DoubleOf(V)
    Case VT_CURRENCY: PutCurrency Out, -MemLongLong(V + 8)
    Case VT_DECIMAL: PutDecimal Out, -VarToDecimal(V, 0)
    Case VT_LONG128: L128Variant OP_SUB, Out, 0, MemLong128(V + 8)
    Case Else: WholeArith OP_SUB, Out, 0, WholeAt(V), WholeType(t, VT_EMPTY)
    End Select
End Sub

' ---------------------------------------------------------------- text

' The text of V for & and Like: "" for Empty and Null. A new String is in Made too (the caller frees it).
Private Function TextOf(ByVal V As LongLong, ByRef Made As LongLong) As LongLong
    Select Case VtOf(V)
    Case VT_STRING: TextOf = MemLongLong(V + 8)
    Case VT_EMPTY, VT_NULL
    Case Else
        Made = VarToStr(V, 0)
        TextOf = Made
    End Select
End Function

Public Sub VarCat(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As LongLong, b As LongLong, ma As LongLong, mb As LongLong
    If VtOf(L) = VT_OBJECT Or VtOf(R) = VT_OBJECT Then ObjectVarCat Out, L, R: Exit Sub
    If VtOf(L) = VT_NULL And VtOf(R) = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    On Error GoTo Failed
    a = TextOf(L, ma)
    b = TextOf(R, mb)
    a = StrConcat(a, b)
    MemLongLong(Out) = VT_STRING
    MemLongLong(Out + 8) = a
    StrFree ma
    StrFree mb
    Exit Sub
Failed:
    StrFree ma
    StrFree mb
    RaisePending
End Sub

Public Sub VarLike(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As LongLong, b As LongLong, ma As LongLong, mb As LongLong
    If VtOf(L) = VT_OBJECT Or VtOf(R) = VT_OBJECT Then ObjectVarLike Out, L, R: Exit Sub
    NeedValue VtOf(L)
    NeedValue VtOf(R)
    If VtOf(L) = VT_NULL Or VtOf(R) = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    On Error GoTo Failed
    a = TextOf(L, ma)
    b = TextOf(R, mb)
    PutBoolean Out, StrLike(a, b)
    StrFree ma
    StrFree mb
    Exit Sub
Failed:
    StrFree ma
    StrFree mb
    RaisePending
End Sub

' ---------------------------------------------------------------- comparing

' L against R: -1 less, 0 equal, 1 greater, 2 not known (Null). Typed: 1 when L and 2 when R is no Variant in the
' program, which decides between a number and text: beside a typed number the text is read as a number (one that
' cannot be read is greater), beside a typed String the number becomes text, and between two Variants every number is
' less than any text.
Private Function Compared(ByVal L As LongLong, ByVal R As LongLong, ByVal Typed As Long) As Long
    Dim tl As Long, tr As Long, x As LongLong, y As LongLong, u As Double, w As Double
    tl = VtOf(L)
    tr = VtOf(R)
    If tl = VT_DOUBLE And tr = VT_DOUBLE Then
        MemLongLong(VarPtr(u)) = MemLongLong(L + 8)
        MemLongLong(VarPtr(w)) = MemLongLong(R + 8)
        If u < w Then Compared = -1 Else If u > w Then Compared = 1
        Exit Function
    End If
    If tl = VT_OBJECT Or tr = VT_OBJECT Then Compared = ObjectsCompared(L, R, Typed): Exit Function
    If tl = VT_ERROR And tr = VT_ERROR Then
        x = MemLong(L + 8)
        y = MemLong(R + 8)
        Compared = Sgn(x - y)
        Exit Function
    End If
    NeedValue tl
    NeedValue tr
    If tl = VT_NULL Or tr = VT_NULL Then
        Compared = 2
    ElseIf tl = VT_STRING Then
        If tr = VT_STRING Then
            Compared = StrCompare(MemLongLong(L + 8), MemLongLong(R + 8))
        ElseIf tr = VT_EMPTY Then
            Compared = StrCompare(MemLongLong(L + 8), 0)
        Else
            Compared = -WithText(R, MemLongLong(L + 8), (Typed And 2) <> 0, (Typed And 1) <> 0)
        End If
    ElseIf tr = VT_STRING Then
        If tl = VT_EMPTY Then
            Compared = StrCompare(0, MemLongLong(R + 8))
        Else
            Compared = WithText(L, MemLongLong(R + 8), (Typed And 1) <> 0, (Typed And 2) <> 0)
        End If
    Else
        Compared = NumbersCompared(L, R)
    End If
End Function

' Two numbers: whole numbers, Currencies and Decimals exactly, a Decimal with a Double or Single as those, a Single with a
' Double as Singles, a Date with anything and all others as Doubles.
Private Function NumbersCompared(ByVal L As LongLong, ByVal R As LongLong) As Long
    Dim tl As Long, tr As Long, a As LongLong, b As LongLong, x As Double, y As Double
    tl = VtOf(L)
    tr = VtOf(R)
    If IsWhole(tl) And IsWhole(tr) Then
        a = WholeAt(L)
        b = WholeAt(R)
        If a < b Then NumbersCompared = -1 Else NumbersCompared = -(a > b)
    ElseIf tl = VT_DATE Or tr = VT_DATE Then
        x = DoubleOf(L)
        y = DoubleOf(R)
        If x < y Then NumbersCompared = -1 Else NumbersCompared = -(x > y)
    ElseIf tl = VT_LONG128 And (IsAnyWhole(tr) Or tr = VT_CURRENCY Or tr = VT_DECIMAL) Then
        NumbersCompared = BigCompared(MemLong128(L + 8), R)
    ElseIf tr = VT_LONG128 And (IsWhole(tl) Or tl = VT_CURRENCY Or tl = VT_DECIMAL) Then
        NumbersCompared = -BigCompared(MemLong128(R + 8), L)
    ElseIf tl = VT_DECIMAL Or tr = VT_DECIMAL Then
        If tl = VT_SINGLE Or tr = VT_SINGLE Then
            x = VarToDouble(L, True, 0)
            y = VarToDouble(R, True, 0)
        ElseIf tl = VT_DOUBLE Or tr = VT_DOUBLE Then
            x = DoubleOf(L)
            y = DoubleOf(R)
        Else
            NumbersCompared = DecCompare(VarToDecimal(L, 0), VarToDecimal(R, 0))
            Exit Function
        End If
        If x < y Then NumbersCompared = -1 Else NumbersCompared = -(x > y)
    ElseIf tl = VT_CURRENCY Then
        If tr = VT_SINGLE Or tr = VT_DOUBLE Then
            NumbersCompared = CurCompare(MemLongLong(L + 8), DoubleOf(R))
        Else
            NumbersCompared = -UnitsCompared(R, MemLongLong(L + 8))
        End If
    ElseIf tr = VT_CURRENCY Then
        If tl = VT_SINGLE Or tl = VT_DOUBLE Then
            NumbersCompared = -CurCompare(MemLongLong(R + 8), DoubleOf(L))
        Else
            NumbersCompared = UnitsCompared(L, MemLongLong(R + 8))
        End If
    Else
        x = DoubleOf(L)
        y = DoubleOf(R)
        If tl = VT_SINGLE And tr = VT_DOUBLE Then
            If Abs(y) < 3.4028235677973366E+38 Then y = CSng(y)
        ElseIf tl = VT_DOUBLE And tr = VT_SINGLE Then
            If Abs(x) < 3.4028235677973366E+38 Then x = CSng(x)
        End If
        If x < y Then NumbersCompared = -1 Else NumbersCompared = -(x > y)
    End If
End Function

' A Long128 against the whole number, Currency or Decimal V, exactly.
Private Function BigCompared(ByVal A As Long128, ByVal V As LongLong) As Long
    Dim b As Long128
    If VtOf(V) = VT_CURRENCY Or VtOf(V) = VT_DECIMAL Then
        BigCompared = L128CompareDec(A, VarToDecimal(V, 0))
    Else
        b = VarToLong128(V, 0)
        If A < b Then BigCompared = -1 Else BigCompared = -(A > b)
    End If
End Function

' The whole number or Currency V against a Currency of Units.
Private Function UnitsCompared(ByVal V As LongLong, ByVal Units As LongLong) As Long
    Dim n As LongLong
    If VtOf(V) = VT_CURRENCY Then
        n = MemLongLong(V + 8)
    Else
        n = WholeAt(V)
        If n > MAXCUR Then UnitsCompared = 1: Exit Function
        If n < -MAXCUR Then UnitsCompared = -1: Exit Function
        n = n * 10000
    End If
    If n < Units Then UnitsCompared = -1 Else UnitsCompared = -(n > Units)
End Function

' The number V against the text S.
Private Function WithText(ByVal V As LongLong, ByVal S As LongLong, ByVal NumberTyped As Boolean, ByVal TextTyped As Boolean) As Long
    Dim b As Box, t As LongLong
    WithText = -1
    If NumberTyped Then
        If TextAs(S, VtOf(V), VarPtr(b)) Then
            WithText = NumbersCompared(V, VarPtr(b))
        ElseIf TextAs(S, VT_DOUBLE, VarPtr(b)) Then
            ' a number the type of V cannot hold
            If DoubleOf(VarPtr(b)) < 0 Then WithText = 1
        End If
    ElseIf TextTyped Then
        t = VarToStr(V, 0)
        WithText = StrCompare(t, S)
        StrFree t
    End If
End Function

' Text to a Boolean, a Currency, a Decimal, a Date or (any other type T) a Double in B; False when it cannot be read. The program's Err
' stays as it is.
Private Function TextAs(ByVal S As LongLong, ByVal T As Long, ByVal B As LongLong) As Boolean
    Dim e As ErrBox
    ErrSave VarPtr(e)
    On Error GoTo NotOne
    If T = VT_BOOLEAN Then
        PutBoolean B, StrToBoolean(S)
    ElseIf T = VT_CURRENCY Then
        PutCurrency B, StrToCurrency(S)
    ElseIf T = VT_DECIMAL Then
        PutDecimal B, DecFromText(S)
    ElseIf T = VT_DATE Then
        PutDate B, StrToDate(S)
    Else
        MemLongLong(B + 8) = StrToDouble(S, False)
        MemLongLong(B) = VT_DOUBLE
    End If
    TextAs = True
    GoTo Done
NotOne:
    Resume Done
Done:
    TerminateEnd 0, VarPtr(e)
End Function

' Whether L Op R holds. Op: 1 =, 2 <>, 3 <, 4 >, 5 <=, 6 >=. False with Null (a condition).
Public Function VarTest(ByVal L As LongLong, ByVal R As LongLong, ByVal Op As Long, ByVal Typed As Long) As Boolean
    VarTest = Holds(Compared(L, R, Typed), Op)
End Function

Private Function Holds(ByVal C As Long, ByVal Op As Long) As Boolean
    If C = 2 Then Exit Function
    Select Case Op
    Case 1: Holds = (C = 0)
    Case 2: Holds = (C <> 0)
    Case 3: Holds = (C < 0)
    Case 4: Holds = (C > 0)
    Case 5: Holds = (C <= 0)
    Case Else: Holds = (C >= 0)
    End Select
End Function

' L Op R as a value: a Boolean, or Null.
Public Sub VarCompare(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong, ByVal Op As Long, ByVal Typed As Long)
    Dim c As Long
    c = Compared(L, R, Typed)
    If c = 2 Then MemLongLong(Out) = VT_NULL Else PutBoolean Out, Holds(c, Op)
End Sub

' ---------------------------------------------------------------- objects as operands: their default values

' (Each operator has one of its own: one for all would bring all operators into every program that adds two Variants.)
Private Sub ObjectVarAdd(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarAdd Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarSub(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarSub Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarMul(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarMul Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarDiv(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarDiv Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarPow(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarPow Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarCat(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarCat Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarLike(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarLike Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectDivideWhole(ByVal Op As Long, ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    DivideWhole Op, Out, L, R
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarLogic(ByVal Op As Long, ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    VarLogic Out, L, R, Op
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

Private Sub ObjectVarNeg(ByVal Out As LongLong, ByVal L As LongLong)
    Dim a As Box
    On Error GoTo Failed
    VarDefault L, VarPtr(a)
    VarNeg Out, VarPtr(a)
    VarFree VarPtr(a)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    RaisePending
End Sub

Private Sub ObjectVarNot(ByVal Out As LongLong, ByVal L As LongLong)
    Dim a As Box
    On Error GoTo Failed
    VarDefault L, VarPtr(a)
    VarNot Out, VarPtr(a)
    VarFree VarPtr(a)
    Exit Sub
Failed:
    VarFree VarPtr(a)
    RaisePending
End Sub

Private Function ObjectsCompared(ByVal L As LongLong, ByVal R As LongLong, ByVal Typed As Long) As Long
    Dim a As Box, b As Box
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    ObjectsCompared = Compared(L, R, Typed)
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Function
Failed:
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Function

' ---------------------------------------------------------------- comparing without case (Option Compare Text)
' (Procedures of their own: only a program that uses them then contains the tables of TextOrder.)

' As Compared, with text in the user's order.
Private Function TextCompared(ByVal L As LongLong, ByVal R As LongLong, ByVal Typed As Long) As Long
    Dim a As Box, b As Box, s As LongLong, tl As Long, tr As Long
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    tl = VtOf(L)
    tr = VtOf(R)
    If tl = VT_STRING And tr = VT_STRING Then
        TextCompared = TextCompare(MemLongLong(L + 8), MemLongLong(R + 8))
    ElseIf tl = VT_STRING And (Typed And 3) = 1 And IsNumberType(tr) Then
        s = VarToStr(R, 0)
        TextCompared = TextCompare(MemLongLong(L + 8), s)
    ElseIf tr = VT_STRING And (Typed And 3) = 2 And IsNumberType(tl) Then
        s = VarToStr(L, 0)
        TextCompared = TextCompare(s, MemLongLong(R + 8))
    Else
        TextCompared = Compared(L, R, Typed)
    End If
    StrFree s
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Function
Failed:
    StrFree s
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Function

' A value that beside a typed String is compared as its text.
Private Function IsNumberType(ByVal T As Long) As Boolean
    Select Case T
    Case VT_EMPTY, VT_NULL, VT_STRING, VT_OBJECT, VT_ERROR
    Case Else: IsNumberType = T < 8192            ' (no array)
    End Select
End Function

Public Function VarTestText(ByVal L As LongLong, ByVal R As LongLong, ByVal Op As Long, ByVal Typed As Long) As Boolean
    VarTestText = Holds(TextCompared(L, R, Typed), Op)
End Function

Public Sub VarCompareText(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong, ByVal Op As Long, ByVal Typed As Long)
    Dim c As Long
    c = TextCompared(L, R, Typed)
    If c = 2 Then MemLongLong(Out) = VT_NULL Else PutBoolean Out, Holds(c, Op)
End Sub

Public Sub VarLikeText(ByVal Out As LongLong, ByVal L As LongLong, ByVal R As LongLong)
    Dim a As Box, b As Box, ma As LongLong, mb As LongLong
    On Error GoTo Failed
    If VtOf(L) = VT_OBJECT Then VarDefault L, VarPtr(a): L = VarPtr(a)
    If VtOf(R) = VT_OBJECT Then VarDefault R, VarPtr(b): R = VarPtr(b)
    NeedValue VtOf(L)
    NeedValue VtOf(R)
    If VtOf(L) = VT_NULL Or VtOf(R) = VT_NULL Then
        MemLongLong(Out) = VT_NULL
    Else
        PutBoolean Out, TextLike(TextOf(L, ma), TextOf(R, mb))
    End If
    StrFree ma
    StrFree mb
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    Exit Sub
Failed:
    StrFree ma
    StrFree mb
    VarFree VarPtr(a)
    VarFree VarPtr(b)
    RaisePending
End Sub

' ---------------------------------------------------------------- For with a Variant counter

' The type two values of types A and B count in: error 94 with Null, 13 with what is no number. Text counts as a Double.
Private Function LoopType(ByVal A As Long, ByVal B As Long) As Long
    If A = VT_OBJECT Or B = VT_OBJECT Then RaiseNumber 13
    NeedValue A
    NeedValue B
    If A = VT_NULL Or B = VT_NULL Then RaiseNumber 94
    If IsWhole(A) And IsWhole(B) Then
        LoopType = WholeType(A, B)
    ElseIf IsAnyWhole(A) And IsAnyWhole(B) Then
        LoopType = VT_LONG128
    ElseIf A = VT_DECIMAL Or B = VT_DECIMAL Then
        LoopType = VT_DECIMAL
    ElseIf A = VT_DATE Or B = VT_DATE Then
        LoopType = VT_DATE
    ElseIf A = VT_CURRENCY Or B = VT_CURRENCY Then
        LoopType = VT_CURRENCY
    ElseIf A = VT_STRING Or B = VT_STRING Or Not (KeepsSingle(A) And KeepsSingle(B)) Then
        LoopType = VT_DOUBLE
    Else
        LoopType = VT_SINGLE
    End If
End Function

' Out = V as type T.
Private Sub PutAs(ByVal Out As LongLong, ByVal V As LongLong, ByVal T As Long)
    Select Case T
    Case VT_DOUBLE: PutDouble Out, VarToDouble(V, False, 0)
    Case VT_SINGLE: PutSingle Out, VarToDouble(V, True, 0)
    Case VT_CURRENCY: PutCurrency Out, VarToCurrency(V, 0)
    Case VT_DATE: PutDate Out, VarToDate(V, 0)
    Case VT_DECIMAL: PutDecimal Out, VarToDecimal(V, 0)
    Case VT_LONG128: PutLong128 Out, VarToLong128(V, 0)
    Case Else: PutWhole Out, WholeAt(V), T
    End Select
End Sub

' For Counter = First To Last Step Stp: Limit and Increment (kept for Next) get the last value and the step. Gives
' whether the loop is entered.
Public Function VarForStart(ByVal Counter As LongLong, ByVal First As LongLong, ByVal Last As LongLong, ByVal Stp As LongLong, _
    ByVal Limit As LongLong, ByVal Increment As LongLong) As Boolean
    Dim t As Long, b As Box
    t = LoopType(LoopType(VtOf(First), VtOf(Stp)), VtOf(Last))
    PutAs VarPtr(b), First, t
    PutAs Limit, Last, t
    PutAs Increment, Stp, t
    VarMove Counter, VarPtr(b)
    VarForStart = GoesOn(Counter, Limit, Increment)
End Function

' Whether a loop whose counter has the value Counter goes on (the counter of any type, as the loop's).
Public Function VarForGoesOn(ByVal Counter As LongLong, ByVal Limit As LongLong, ByVal Increment As LongLong) As Boolean
    Dim a As Box
    PutAs VarPtr(a), Counter, LoopType(VtOf(Counter), VtOf(Limit))
    VarForGoesOn = GoesOn(VarPtr(a), Limit, Increment)
End Function

Private Function GoesOn(ByVal Counter As LongLong, ByVal Limit As LongLong, ByVal Increment As LongLong) As Boolean
    Dim zero As Box
    If NumbersCompared(Increment, VarPtr(zero)) >= 0 Then
        GoesOn = NumbersCompared(Counter, Limit) <= 0
    Else
        GoesOn = NumbersCompared(Counter, Limit) >= 0
    End If
End Function

' Next: the counter plus the step, in a wider type when it no longer fits; gives whether the loop goes on. A Currency, Decimal or
' Double that would be too large ends the loop and stays as it is.
Public Function VarForNext(ByVal Counter As LongLong, ByVal Limit As LongLong, ByVal Increment As LongLong) As Boolean
    Dim t As Long, a As Box, b As Box, e As ErrBox
    t = VtOf(Counter)
    If t = VtOf(Increment) And (t = VT_LONG Or t = VT_INTEGER) Then
        PutWhole Counter, WholeAt(Counter) + WholeAt(Increment), t
        VarForNext = GoesOn(Counter, Limit, Increment)
        Exit Function
    End If
    If t = VT_OBJECT Then
        VarDefault Counter, VarPtr(a)
        VarMove Counter, VarPtr(a)
        t = VtOf(Counter)
    End If
    t = LoopType(LoopType(t, VtOf(Increment)), VtOf(Limit))
    PutAs VarPtr(a), Counter, t
    ErrSave VarPtr(e)
    On Error GoTo TooLarge
    NumberArith OP_ADD, VarPtr(b), VarPtr(a), Increment
    On Error GoTo 0
    TerminateEnd 0, VarPtr(e)
    VarMove Counter, VarPtr(b)
    ' (past the LongLongs or Long128s, as a Double, it is beyond every limit, also where a Double cannot tell)
    If (t = VT_LONGLONG Or t = VT_LONG128) And VtOf(Counter) = VT_DOUBLE Then Exit Function
    VarForNext = GoesOn(Counter, Limit, Increment)
    Exit Function
TooLarge:
    Resume Done
Done:
    TerminateEnd 0, VarPtr(e)
End Function
