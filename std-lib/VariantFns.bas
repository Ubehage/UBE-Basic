Attribute VB_Name = "VariantFns"
' The library's functions with a Variant argument (compiler/DESIGN.md "Library functions with Variants"). The compiler
' calls these with addresses of Variants that hold no object and are no references (VarPlain, VarText). A result Out is
' the address of a Variant that holds nothing yet.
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
Private Const VT_VARIANT As Long = 12
Private Const VT_DECIMAL As Long = 14
Private Const VT_BYTE As Long = 17
Private Const VT_LONGLONG As Long = 20
Private Const VT_LONG128 As Long = 128
Private Const VT_ARRAY As Long = 8192
Private Const VT_BYREF As Long = 16384

Private Const AD_DATA As Long = 48
Private Const AD_COUNT As Long = 56
Private Const AD_LOWER As Long = 64

Private Const MISSING_CODE As Long = &H80020004

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

' ---------------------------------------------------------------- arguments

' The Variant that V is, or that shows (in Tmp, borrowed) what the reference V refers to.
Public Function VarSeen(ByVal V As LongLong, ByVal Tmp As LongLong) As LongLong
    If (MemInteger(V) And VT_BYREF) <> 0 Then VarSeen = VarView(V, Tmp) Else VarSeen = V
End Function

' V, or Tmp with the default value of the object it holds.
Public Function VarPlain(ByVal V As LongLong, ByVal Tmp As LongLong) As LongLong
    VarPlain = V
    If MemInteger(V) <> VT_OBJECT Then Exit Function
    VarDefault V, Tmp
    VarPlain = Tmp
End Function

' V when it holds a String or Null, else Tmp with the text of its value (Null of an object's default value).
Public Function VarText(ByVal V As LongLong, ByVal Tmp As LongLong) As LongLong
    Dim s As LongLong
    VarText = V
    If MemInteger(V) = VT_STRING Or MemInteger(V) = VT_NULL Then Exit Function
    VarText = Tmp
    V = VarPlain(V, Tmp)
    If MemInteger(V) = VT_STRING Or MemInteger(V) = VT_NULL Then Exit Function
    s = VarToStr(V, 0)
    VarFree Tmp
    MemLongLong(Tmp) = VT_STRING
    MemLongLong(Tmp + 8) = s
End Function

' The String variable in V when it holds one (borrowed), else Slot with the text of its value.
Public Function VarTextSlot(ByVal V As LongLong, ByVal Slot As LongLong) As LongLong
    If MemInteger(V) = VT_STRING Then VarTextSlot = V + 8: Exit Function
    MemLongLong(Slot) = VarToStr(V, 0)
    VarTextSlot = Slot
End Function

Private Function IsMissed(ByVal V As LongLong) As Boolean
    If MemInteger(V) = VT_ERROR Then IsMissed = (MemLong(V + 8) = MISSING_CODE)
End Function

' V, or Other when V is a missing argument.
Public Function VarGiven(ByVal V As LongLong, ByVal Other As LongLong) As LongLong
    If IsMissed(V) Then VarGiven = Other Else VarGiven = V
End Function

' Where the String of the Variant V is that the Mid statement, LSet or RSet changes: V becomes a String first. One that refers
' to a variable of another type than String or Variant: error 13.
Private Function TextPlace(ByVal V As LongLong) As LongLong
    Dim t As Box
    If MemInteger(V) = VT_BYREF + VT_STRING Then TextPlace = MemLongLong(V + 8): Exit Function
    V = VarTarget(V)
    If MemInteger(V) <> VT_STRING Then
        t.Value = VarToStr(V, 0)
        t.Word = VT_STRING
        VarMove V, VarPtr(t)
    End If
    TextPlace = V + 8
End Function

' LSet (AtRight 0) or RSet on a Variant.
Public Sub VarPadSet(ByVal V As LongLong, ByVal Source As LongLong, ByVal AtRight As Long)
    StrPadSet TextPlace(V), Source, AtRight
End Sub

' The Mid statement on a Variant.
Public Sub VarMidAssign(Target As Variant, ByVal Start As LongLong, Optional ByVal Length As LongLong = 9223372036854775807^, _
    Optional Replacement As String)
    StrMidWrite MemLongLong(TextPlace(VarPtr(Target))), Start, Length, StrPtr(Replacement)
End Sub

' The MidB statement.
Public Sub VarMidBAssign(Target As Variant, ByVal Start As LongLong, Optional ByVal Length As LongLong = 9223372036854775807^, _
    Optional Replacement As String)
    StrMidBWrite MemLongLong(TextPlace(VarPtr(Target))), Start, Length, StrPtr(Replacement)
End Sub

' ---------------------------------------------------------------- text of numbers

' Str of a value that is not Null.
Public Function VarStrText(ByVal V As LongLong) As String
    Dim t As Box, s As LongLong
    Select Case MemInteger(V)
    Case VT_BOOLEAN, VT_DATE
        VarStrText = StrTake(VarToStr(V, 0))
        Exit Function
    Case VT_EMPTY
        t.Word = VT_DOUBLE
        V = VarPtr(t)
    Case Else
        NeedValue MemInteger(V)
        V = NumberIn(V, VarPtr(t), 0)
    End Select
    s = VarToStr(V, 0)
    On Error GoTo Failed
    VarStrText = StrTake(StrSpaced(s))
    StrFree s
    Exit Function
Failed:
    StrFree s
    RaisePending
End Function

' Hex (DigitBits 4) or Oct (3) of a value that is not Null.
Public Function VarBitsText(ByVal V As LongLong, ByVal DigitBits As Long) As String
    Dim bits As Long
    NeedValue MemInteger(V)
    If MemInteger(V) = VT_LONG128 Then VarBitsText = StrTake(L128ToBits(MemLong128(V + 8), DigitBits)): Exit Function
    Select Case MemInteger(V)
    Case VT_BYTE: bits = 8
    Case VT_INTEGER, VT_BOOLEAN: bits = 16
    Case VT_LONG: bits = 32
    Case VT_LONGLONG: bits = 64
    End Select
    VarBitsText = StrTake(StrFromBits(VarToWhole(V, 64, 0), bits, DigitBits))
End Function

' String(Number, V) of a V that is not Null: its first character, or the character with the code V.
Public Function VarRepeat(ByVal Number As LongLong, ByVal V As LongLong) As String
    If Number < 0 Then RaiseNumber 5
    If MemInteger(V) = VT_STRING Then
        VarRepeat = StrRepeatFirst(Number, MemLongLong(V + 8))
    Else
        VarRepeat = StrRepeatCode(Number, VarToWhole(V, 64, 0))
    End If
End Function

' ---------------------------------------------------------------- numbers

' V as a number: text as a Double, Empty and a Boolean as an Integer (in Tmp); error 13 when it is none.
Private Function NumberOf(ByVal V As LongLong, ByVal Tmp As LongLong) As LongLong
    Dim t As Long
    t = MemInteger(V)
    NeedValue t
    If t = VT_EMPTY Or t = VT_BOOLEAN Then
        MemLongLong(Tmp) = VT_INTEGER
        MemLongLong(Tmp + 8) = WholeAt(V)
        NumberOf = Tmp
    Else
        NumberOf = NumberIn(V, Tmp, 0)
    End If
End Function

' Abs: the type stays, but the smallest number of a type of whole numbers takes the next wider type.
Public Sub VarAbs(ByVal Out As LongLong, ByVal V As LongLong)
    Dim t As Box, n As LongLong
    If MemInteger(V) = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    V = NumberOf(V, VarPtr(t))
    Select Case MemInteger(V)
    Case VT_DOUBLE: PutDouble Out, Abs(DoubleOf(V))
    Case VT_DATE: PutDate Out, Abs(DoubleOf(V))
    Case VT_SINGLE: PutSingle Out, Abs(DoubleOf(V))
    Case VT_CURRENCY: PutCurrency Out, Abs(MemLongLong(V + 8))
    Case VT_DECIMAL: PutDecimal Out, Abs(VarToDecimal(V, 0))
    Case VT_LONG128
        If MemLong128(V + 8) < 0 Then L128Variant 2, Out, 0, MemLong128(V + 8) Else VarCopy Out, V
    Case Else
        n = WholeAt(V)
        If n >= 0 Then
            PutWhole Out, n, MemInteger(V)
        ElseIf n = -9223372036854775807^ - 1 Then
            PutDouble Out, 9223372036854775808#
        Else
            PutWhole Out, -n, MemInteger(V)
        End If
    End Select
End Sub

' Int (Down) or Fix.
Public Sub VarWholePart(ByVal Out As LongLong, ByVal V As LongLong, ByVal Down As Boolean)
    Dim t As Box, d As Double, n As LongLong, r As LongLong
    If MemInteger(V) = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    V = NumberOf(V, VarPtr(t))
    Select Case MemInteger(V)
    Case VT_DOUBLE, VT_SINGLE, VT_DATE
        d = DoubleOf(V)
        If Down Then d = Int(d) Else d = Fix(d)
        If MemInteger(V) = VT_SINGLE Then
            PutSingle Out, d
        ElseIf MemInteger(V) = VT_DATE Then
            PutDate Out, d
        Else
            PutDouble Out, d
        End If
    Case VT_CURRENCY
        n = MemLongLong(V + 8)
        r = n Mod 10000
        n = n - r
        If Down And r < 0 Then n = n - 10000
        PutCurrency Out, n
    Case VT_DECIMAL: PutDecimal Out, DecWhole(VarToDecimal(V, 0), Down)
    Case VT_LONG128: VarCopy Out, V
    Case Else: PutWhole Out, WholeAt(V), MemInteger(V)
    End Select
End Sub

' Round to Places decimals (which are checked first).
Public Sub VarRoundTo(ByVal Out As LongLong, ByVal V As LongLong, ByVal Places As Long)
    Dim t As Box
    If Places < 0 Then RaiseNumber 5
    If MemInteger(V) = VT_NULL Then MemLongLong(Out) = VT_NULL: Exit Sub
    V = NumberOf(V, VarPtr(t))
    Select Case MemInteger(V)
    Case VT_DOUBLE: PutDouble Out, RoundFloat(DoubleOf(V), Places, False)
    Case VT_DATE: PutDate Out, RoundFloat(DoubleOf(V), Places, False)
    Case VT_SINGLE: PutSingle Out, RoundFloat(DoubleOf(V), Places, True)
    Case VT_CURRENCY: PutCurrency Out, CurRound(MemLongLong(V + 8), Places)
    Case VT_DECIMAL: PutDecimal Out, DecRound(VarToDecimal(V, 0), Places)
    Case VT_LONG128: VarCopy Out, V
    Case Else: PutWhole Out, WholeAt(V), MemInteger(V)
    End Select
End Sub

' Sgn; Null is error 94 (as VB6).
Public Function VarSign(ByVal V As LongLong) As Integer
    Dim t As Box
    If MemInteger(V) = VT_NULL Then RaiseNumber 94
    V = NumberOf(V, VarPtr(t))
    Select Case MemInteger(V)
    Case VT_DOUBLE, VT_SINGLE, VT_DATE: VarSign = Sgn(DoubleOf(V))
    Case VT_CURRENCY: VarSign = Sgn(MemLongLong(V + 8))
    Case VT_DECIMAL: VarSign = Sgn(VarToDecimal(V, 0))
    Case VT_LONG128: VarSign = Sgn(MemLong128(V + 8))
    Case Else: VarSign = Sgn(WholeAt(V))
    End Select
End Function

' Randomize with a Variant: a missing one is the time of day.
Public Sub RndSeedVariant(ByVal V As LongLong)
    If IsMissed(V) Then RndSeedTimer Else RndSeed VarToDouble(V, False, 0)
End Sub

' ---------------------------------------------------------------- Join

' Join of any array but a String() (which Strings.Join takes): one of Variants, or a Variant with either. Error 13 when
' it is no array, 5 when it has another type.
Public Function JoinAny(SourceArray As Variant, Optional Delimiter As String = " ") As String
    Dim b As Box, v As LongLong, d As LongLong, n As LongLong, i As LongLong, t() As String, lo As LongLong
    v = VarSeen(VarPtr(SourceArray), VarPtr(b))
    If MemInteger(v) < VT_ARRAY Then RaiseNumber 13
    d = MemLongLong(v + 8)
    If MemInteger(v) = VT_ARRAY + VT_STRING Then JoinAny = JoinStrings(d, StrPtr(Delimiter)): Exit Function
    If MemInteger(v) <> VT_ARRAY + VT_VARIANT Then RaiseNumber 5
    If d = 0 Then Exit Function
    If MemLongLong(d) <> 1 Then RaiseNumber 5
    n = MemLongLong(d + AD_COUNT)
    If n < 1 Then Exit Function
    ReDim t(0 To n - 1)
    lo = MemLongLong(d + AD_LOWER)
    For i = 0 To n - 1
        t(i) = SourceArray(lo + i)
    Next
    JoinAny = JoinStrings(MemLongLong(VarPtr(t)), StrPtr(Delimiter))
End Function

' Filter of any array but a String(): one of Variants, whose elements count as their texts, or a Variant with either. Error 13
' when it is no such array.
Public Function FilterAny(SourceArray As Variant, Match As String, Optional ByVal Include As Boolean = True, _
    Optional ByVal Compare As Long) As String()
    Dim b As Box, v As LongLong, d As LongLong, n As LongLong, i As LongLong, t() As String, lo As LongLong, k As LongLong
    v = VarSeen(VarPtr(SourceArray), VarPtr(b))
    If MemInteger(v) <> VT_ARRAY + VT_STRING And MemInteger(v) <> VT_ARRAY + VT_VARIANT Then RaiseNumber 13
    d = MemLongLong(v + 8)
    If d <> 0 And MemInteger(v) = VT_ARRAY + VT_VARIANT Then
        If MemLongLong(d) <> 1 Then RaiseNumber 13
        n = MemLongLong(d + AD_COUNT)
        ReDim t(0 To n - 1)
        lo = MemLongLong(d + AD_LOWER)
        For i = 0 To n - 1
            t(i) = SourceArray(lo + i)
        Next
        d = MemLongLong(VarPtr(t))
    End If
    If Compare <> 0 Then k = SearchTable(Compare, False)
    FilterAny = Filtered(d, StrPtr(Match), Include, k)
End Function

' The Strings of the array D (its descriptor, or 0) with the String at F between them.
Public Function JoinStrings(ByVal D As LongLong, ByVal F As LongLong) As String
    Dim n As LongLong, m As LongLong, i As LongLong, p As LongLong, total As LongLong, r As LongLong, o As LongLong, k As LongLong
    If D = 0 Then Exit Function
    If MemLongLong(D) <> 1 Then RaiseNumber 5
    n = MemLongLong(D + AD_COUNT)
    If n < 1 Then Exit Function
    p = MemLongLong(D + AD_DATA)
    m = StrLenB(F) And -2
    For i = 0 To n - 1
        total = total + (StrLenB(MemLongLong(p + i * 8)) And -2)
    Next
    r = StrAlloc(total + m * (n - 1))
    o = r
    For i = 0 To n - 1
        If i > 0 And m > 0 Then MemCopy o, F, m: o = o + m
        k = StrLenB(MemLongLong(p + i * 8)) And -2
        If k > 0 Then MemCopy o, MemLongLong(p + i * 8), k: o = o + k
    Next
    JoinStrings = StrTake(r)
End Function
