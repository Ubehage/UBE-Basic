Attribute VB_Name = "Math"
'VB6's functions on numbers (VBA.Math, and CDbl, CSng, CInt, CBool, CByte and CLngLng of VBA.Conversion), as UBE library code. The
'Public ones take whole numbers (LongLong); for a Single or Double the compiler calls the version for that type
'instead (AbsDouble, AbsSingle, AbsCurrency and the like), which keeps the fraction and gives that type, as VB6
'does. Round of a Single or Double is in Strings (StringRoundDouble), beside the decimal digits it works on; of a
'Currency here (RoundCurrency).
Option Explicit

'Rnd's seed (24 bits) Xor 327680, VB6's first seed, so that it starts as 0.
'One sequence for the whole program, as in VB6 (owner, 2026-12-18): every thread's Rnd takes the next number of
'it, and Randomize seeds it for all; RandomLock (LockEnter) lets one thread at a time read and change it.
Private RandomState As LongLong
Private RandomLock As Long

'Returns the next of VB6's random numbers, 0 or more and below 1 (VB6: Rnd, measured 2026-12-13: the same
'numbers in the same order): the seed becomes (seed * &H43FD43FD + &HC39EC3) And &HFFFFFF, and the number is
'seed / 2^24. Before that a negative Number sets the seed from its bits as a Single (Rnd(-1) always gives the
'same number); 0 gives the last number again. Null: error 94, text that is no number error 13.
Public Function Rnd(Optional ByVal Number As Single = 1) As Single
  Dim Seed As LongLong
  Dim Bits As LongLong

  If (Number < 0) Then Bits = (PeekLong(VarPtr(Number)) And 4294967295)
  LockEnter VarPtr(RandomLock)
  Seed = (RandomState Xor 327680)
  If (Number < 0) Then Seed = ((Bits + (Bits \ 16777216)) And 16777215)
  If (Number <> 0) Then Seed = (((Seed * 1140671485) + 12820163) And 16777215)
  RandomState = (Seed Xor 327680)
  LockLeave VarPtr(RandomLock)
  Rnd = (Seed / 16777216)
End Function

'Gives Rnd a new start from a number (VB6: Randomize, measured 2026-12-13): the high 32 bits of Number as a
'Double, their two halves Xor-ed, become bits 8 to 23 of the seed. Without a number the seconds of Timer are
'used. Null: error 94, text that is no number error 13.
Public Sub Randomize(Optional ByVal Number As Variant)
  Dim Value As Double
  Dim High As LongLong
  Dim Seed As LongLong

  On Error GoTo Failed
  If IsMissing(Number) Then Value = Timer() Else Value = Number
  High = (PeekLong(VarPtr(Value) + 4) And 4294967295)
  High = (((High \ 65536) Xor High) And 65535)
  LockEnter VarPtr(RandomLock)
  Seed = (RandomState Xor 327680)
  Seed = ((Seed And 255) Or (High * 256))
  RandomState = (Seed Xor 327680)
  LockLeave VarPtr(RandomLock)
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Returns a number without its sign (VB6: Abs). The smallest LongLong has no positive counterpart: error 6
'(Overflow), raised so the caller's statement fails.
Public Function Abs(ByVal Number As LongLong) As LongLong
  If (Number >= 0) Then
    Abs = Number
  ElseIf (Number = (-9223372036854775807 - 1)) Then
    Err.Raise 6
  Else
    Abs = -Number
  End If
End Function

'Returns the sign of a number: -1, 0 or 1 (VB6: Sgn, an Integer).
Public Function Sgn(ByVal Number As LongLong) As Integer
  If (Number > 0) Then
    Sgn = 1
  ElseIf (Number < 0) Then
    Sgn = -1
  End If
End Function

'Returns the whole part of a whole number: the number itself (VB6: Int).
Public Function Int(ByVal Number As LongLong) As LongLong
  Int = Number
End Function

'Returns the whole part of a whole number: the number itself (VB6: Fix).
Public Function Fix(ByVal Number As LongLong) As LongLong
  Fix = Number
End Function

'Returns a whole number rounded to Decimals places after the point: the number itself (VB6: Round). Decimals
'below 0 or above 22 is error 5 (Invalid procedure call, VB6).
Public Function Round(ByVal Number As LongLong, Optional ByVal Decimals As Long = 0) As LongLong
  If ((Decimals < 0) Or (Decimals > 22)) Then Err.Raise 5
  Round = Number
End Function

'Returns a number as a Double (VB6: CDbl). A String is read as a Double; one too large for a LongLong as a
'whole number is error 6 before the call.
Public Function CDbl(ByVal Number As Double) As Double
  CDbl = Number
End Function

'Returns a number as a Single (VB6: CSng): one too large for a Single is error 6 before the call, one too small
'is 0.
Public Function CSng(ByVal Number As Single) As Single
  CSng = Number
End Function

'Returns a value as an Integer (VB6: CInt): a fraction rounded half to even (CInt(2.5) is 2, CInt(3.5) is 4),
'text read as a number; one outside -32768 to 32767 is error 6, Null error 94. The conversion is the parameter's
'store.
Public Function CInt(ByVal Value As Integer) As Integer
  CInt = Value
End Function

'Returns a value as a Boolean (VB6: CBool): True for any number but 0, text read as storing it does ("True",
'"False", a number; else error 13), Null error 94. The conversion is the parameter's store.
Public Function CBool(ByVal Value As Boolean) As Boolean
  CBool = Value
End Function

'Returns a value as a Byte (VB6: CByte): a fraction rounded half to even, True 255 (VB6), text read as a number;
'one outside 0 to 255 is error 6, Null error 94. The conversion is the parameter's store.
Public Function CByte(ByVal Value As Byte) As Byte
  CByte = Value
End Function

'Returns a value as a LongLong (64-bit VBA: CLngLng; VB6 has none): a fraction rounded half to even, text read
'as a number; one outside a LongLong is error 6, Null error 94. The conversion is the parameter's store.
Public Function CLngLng(ByVal Value As LongLong) As LongLong
  CLngLng = Value
End Function

'Returns a value as a Long128 (UBE's own): a fraction rounded half to even, text read as a number; one outside a
'Long128 is error 6, Null error 94. The conversion is the parameter's store.
Public Function CLng128(ByVal Value As Long128) As Long128
  CLng128 = Value
End Function

'Returns a Long128 without its sign (Abs of a Long128). The smallest has no positive counterpart: error 6.
Private Function AbsLong128(ByVal Number As Long128) As Long128
  If (Number >= 0) Then
    AbsLong128 = Number
  ElseIf (Number = (-170141183460469231731687303715884105727 - 1)) Then
    Err.Raise 6
  Else
    AbsLong128 = -Number
  End If
End Function

'Returns the sign of a Long128: -1, 0 or 1 (an Integer, as Sgn of any number).
Private Function SgnLong128(ByVal Number As Long128) As Integer
  If (Number > 0) Then
    SgnLong128 = 1
  ElseIf (Number < 0) Then
    SgnLong128 = -1
  End If
End Function

'Returns the whole part of a Long128: the number itself (Int of a Long128).
Private Function IntLong128(ByVal Number As Long128) As Long128
  IntLong128 = Number
End Function

'Returns the whole part of a Long128: the number itself (Fix of a Long128).
Private Function FixLong128(ByVal Number As Long128) As Long128
  FixLong128 = Number
End Function

'Returns a Long128 rounded to Decimals places: the number itself; Decimals below 0 or above 22 is error 5, as
'Round of any whole number.
Private Function RoundLong128(ByVal Number As Long128, Optional ByVal Decimals As Long = 0) As Long128
  If ((Decimals < 0) Or (Decimals > 22)) Then Err.Raise 5
  RoundLong128 = Number
End Function

'Returns a Double without its sign (Abs of a Double).
Private Function AbsDouble(ByVal Number As Double) As Double
  If (Number < 0) Then AbsDouble = -Number Else AbsDouble = Number
End Function

'Returns a Single without its sign (Abs of a Single).
Private Function AbsSingle(ByVal Number As Single) As Single
  If (Number < 0) Then AbsSingle = -Number Else AbsSingle = Number
End Function

'Returns the sign of a Double: -1, 0 or 1 (Sgn of a Double, an Integer).
Private Function SgnDouble(ByVal Number As Double) As Integer
  If (Number > 0) Then
    SgnDouble = 1
  ElseIf (Number < 0) Then
    SgnDouble = -1
  End If
End Function

'Returns the sign of a Single: -1, 0 or 1 (Sgn of a Single, an Integer).
Private Function SgnSingle(ByVal Number As Single) As Integer
  If (Number > 0) Then
    SgnSingle = 1
  ElseIf (Number < 0) Then
    SgnSingle = -1
  End If
End Function

'Returns a Double without its fraction, cut toward 0 (Fix of a Double: Fix(-2.5) is -2). From 2^52 up a Double
'has no fraction. Below it, adding and taking away 2^52 rounds to a whole number (half to even); one above the
'size is 1 too large.
Private Function FixDouble(ByVal Number As Double) As Double
  Dim Size As Double
  Dim Whole As Double

  If (Number < 0) Then Size = -Number Else Size = Number
  If Not (Size < 4503599627370496#) Then
    FixDouble = Number
    Exit Function
  End If
  Whole = ((Size + 4503599627370496#) - 4503599627370496#)
  If (Whole > Size) Then Whole = (Whole - 1)
  If (Number < 0) Then FixDouble = -Whole Else FixDouble = Whole
End Function

'Returns a Single without its fraction, cut toward 0 (Fix of a Single).
Private Function FixSingle(ByVal Number As Single) As Single
  FixSingle = FixDouble(Number)
End Function

'Returns the largest whole number not above a Double (Int of a Double: Int(-2.5) is -3).
Private Function IntDouble(ByVal Number As Double) As Double
  Dim Whole As Double

  Whole = FixDouble(Number)
  If (Number < Whole) Then Whole = (Whole - 1)
  IntDouble = Whole
End Function

'Returns the largest whole number not above a Single (Int of a Single).
Private Function IntSingle(ByVal Number As Single) As Single
  IntSingle = IntDouble(Number)
End Function

'Returns a Date without its sign (Abs of a Date: a Date, VB6; -1.25 is 1.25, 1899-12-31 06:00:00). One past
'the last date is error 6, raised here so the caller's statement fails (a Date that is no date: a For counter
'past the last one).
Private Function AbsDate(ByVal Number As Date) As Date
  Dim Result As Double

  Result = AbsDouble(Number)
  If ((Result <= -657435) Or (Result >= 2958466)) Then Err.Raise 6
  AbsDate = Result
End Function

'Returns the sign of a Date: -1, 0 or 1 (Sgn of a Date, an Integer).
Private Function SgnDate(ByVal Number As Date) As Integer
  SgnDate = SgnDouble(Number)
End Function

'Returns a Date without its fraction, cut toward 0 (Fix of a Date: a Date, VB6; -1.25 is -1). Error 6 for one
'outside the dates, raised here (AbsDate).
Private Function FixDate(ByVal Number As Date) As Date
  Dim Result As Double

  Result = FixDouble(Number)
  If ((Result <= -657435) Or (Result >= 2958466)) Then Err.Raise 6
  FixDate = Result
End Function

'Returns the largest whole number not above a Date (Int of a Date: a Date, VB6; -1.25 is -2, which can be
'before the first date: error 6, raised here: AbsDate).
Private Function IntDate(ByVal Number As Date) As Date
  Dim Result As Double

  Result = IntDouble(Number)
  If ((Result <= -657435) Or (Result >= 2958466)) Then Err.Raise 6
  IntDate = Result
End Function

'Returns a number as a Currency (VB6: CCur): a Single or Double is its exact value rounded half to even to 4
'places, a String is read as a Currency, True is -1; one too large is error 6 before the call.
Public Function CCur(ByVal Number As Currency) As Currency
  CCur = Number
End Function

'Returns a Currency without its sign (Abs of a Currency): the smallest has no positive counterpart, error 6,
'raised so the caller's statement fails (as every error of these functions).
Private Function AbsCurrency(ByVal Number As Currency) As Currency
  If (MathUnits(Number) = (-9223372036854775807 - 1)) Then Err.Raise 6
  If (Number < 0) Then AbsCurrency = -Number Else AbsCurrency = Number
End Function

'Returns the sign of a Currency: -1, 0 or 1 (Sgn of a Currency, an Integer).
Private Function SgnCurrency(ByVal Number As Currency) As Integer
  If (Number > 0) Then
    SgnCurrency = 1
  ElseIf (Number < 0) Then
    SgnCurrency = -1
  End If
End Function

'Returns a Currency without its fraction, cut toward 0 (Fix of a Currency: Fix(-1.9999) is -1).
Private Function FixCurrency(ByVal Number As Currency) As Currency
  Dim Units As LongLong

  Units = MathUnits(Number)
  FixCurrency = MathFromUnits(Units - (Units Mod 10000))
End Function

'Returns the largest whole number not above a Currency (Int of a Currency: Int(-1.5) is -2); below the smallest
'Currency is error 6 (Int of -922337203685477.0001).
Private Function IntCurrency(ByVal Number As Currency) As Currency
  Dim Units As LongLong
  Dim Rest As LongLong

  Units = MathUnits(Number)
  Rest = (Units Mod 10000)
  If (Rest < 0) Then Rest = (Rest + 10000)
  If (Units < ((-9223372036854775807 - 1) + Rest)) Then Err.Raise 6
  IntCurrency = MathFromUnits(Units - Rest)
End Function

'Returns a Currency rounded to Decimals places after the point (Round of a Currency), halves to even on its exact
'value, as VB6 does (Round(2.345, 2) is 2.34, Round(2.355, 2) 2.36). From 4 places up it is the number itself
'(VB6: no upper limit, unlike a Double's 22); below 0 is error 5. Past the largest Currency is error 6.
Private Function RoundCurrency(ByVal Number As Currency, Optional ByVal Decimals As Long = 0) As Currency
  Dim Units As LongLong
  Dim Steps As LongLong
  Dim Rest As LongLong
  Dim Whole As LongLong
  Dim Change As LongLong

  If (Decimals < 0) Then Err.Raise 5
  If (Decimals >= 4) Then
    RoundCurrency = Number
    Exit Function
  End If
  Steps = 10
  Do While (Decimals < 3)
    Steps = (Steps * 10)
    Decimals = (Decimals + 1)
  Loop
  Units = MathUnits(Number)
  'Whole: Units cut toward 0 to whole steps; Rest: what is cut off; Change: the step away from 0 when Rest is
  'more than half a step, or half a step and Whole an odd number of steps.
  Rest = (Units Mod Steps)
  Whole = (Units - Rest)
  If (Rest > 0) Then Change = Steps Else Change = -Steps
  If ((Rest * 2) = Change) Then
    If (((Whole \ Steps) Mod 2) = 0) Then Change = 0
  ElseIf (((Rest * 2) < Steps) And ((Rest * 2) > -Steps)) Then
    Change = 0
  End If
  'Each side worked out so it fits 64 bits (whole numbers do not go beyond them on the way either).
  If (Change > 0) Then
    If (Whole > (9223372036854775807 - Change)) Then Err.Raise 6
  ElseIf (Change < 0) Then
    If (Whole < ((-9223372036854775807 - 1) - Change)) Then Err.Raise 6
  End If
  RoundCurrency = MathFromUnits(Whole + Change)
End Function

'Returns the 1/10000ths a Currency holds, as a whole number.
Private Function MathUnits(ByVal Number As Currency) As LongLong
  MathUnits = PeekLongLong(VarPtr(Number))
End Function

'Returns the Currency that holds these 1/10000ths.
Private Function MathFromUnits(ByVal Units As LongLong) As Currency
  Dim Number As Currency

  PokeLongLong VarPtr(Number), Units
  MathFromUnits = Number
End Function

'Returns the square root of a number (VB6: Sqr, a Double): below 0 is error 5 (Invalid procedure call). The
'exponent is halved, the mantissa's root found by Newton's method, and the result then rounded correctly by an
'exact check: the square of the root and of its neighbours' midpoints against the number (MathProduct).
Public Function Sqr(ByVal Number As Double) As Double
  Dim Bits As LongLong
  Dim Field As Long
  Dim Shift As Long
  Dim Scaled As Double
  Dim Root As Double
  Dim Pass As Long
  Dim High As Double
  Dim Low As Double
  Dim Rest As Double
  Dim Unit As Double

  If (Number < 0) Then Err.Raise 5
  If (Number = 0) Then
    Sqr = Number
    Exit Function
  End If
  Bits = MathBits(Number)
  Field = (Bits \ 4503599627370496)
  If (Field = 0) Then
    'Below the normal numbers: made normal first (times 2^54).
    Bits = MathBits(Number * 18014398509481984#)
    Field = (Bits \ 4503599627370496)
    Shift = -27
  End If
  'Scaled from 1 to below 4, an even power of two away from the number.
  If (((Field - 1023) Mod 2) = 0) Then
    Scaled = MathFromBits((Bits And 4503599627370495) + 4607182418800017408)
    Shift = (Shift + ((Field - 1023) \ 2))
  Else
    Scaled = MathFromBits((Bits And 4503599627370495) + 4611686018427387904)
    Shift = (Shift + ((Field - 1024) \ 2))
  End If
  Root = ((Scaled + 1) * 0.5)
  For Pass = 1 To 6
    Root = ((Root + (Scaled / Root)) * 0.5)
  Next Pass
  Unit = 2.2204460492503131E-16
  For Pass = 1 To 2
    Call MathProduct(Root, Root, High, Low)
    Rest = ((Scaled - High) - Low)
    If (Rest > (Root * Unit)) Then
      Root = (Root + Unit)
    ElseIf (Rest < -(Root * Unit)) Then
      Root = (Root - Unit)
    End If
  Next Pass
  Sqr = (Root * MathTwo(Shift))
End Function

'Returns e to the power of a number (VB6: Exp, a Double): above about 709.78 the result is too large, error 6
'(Overflow); below about -745.1 it is 0 (VB6). First the quick way (MathExpQuick), which nearly always settles it;
'otherwise worked out with twice the digits (MathExp) and rounded once (MathRound), so the result is the nearest
'Double; where that is too close to call, the slow exact check decides (MathExpDecide; e^x of a Double other than 0
'is never exactly halfway).
Public Function Exp(ByVal Number As Double) As Double
  Dim High As Double
  Dim Low As Double
  Dim Shift As Long
  Dim Other As Double
  Dim Unsure As Boolean
  Dim Overflow As Boolean
  Dim Value As Double

  If Not (Number <= 709.78271289338397) Then Err.Raise 6
  If (Number < -745.2) Then Exit Function
  If MathExpQuick(Number, 0, 5.4210108624275222E-20, Value) Then
    Exp = Value
    Exit Function
  End If
  Call MathExp(Number, 0, High, Low, Shift)
  Value = MathRound(High, Low, Shift, Other, Unsure, Overflow)
  If Overflow Then Err.Raise 6
  If Unsure Then
    Value = MathExpDecide(Number, Value, Other)
    If Not (Value <= 1.7976931348623157E+308) Then Err.Raise 6
  End If
  Exp = Value
End Function

'Returns the natural logarithm of a number (VB6: Log, a Double): 0 and below is error 5 (Invalid procedure call).
'First the quick way (MathLogQuick, settled when moving High + Low by 2^-65 of it either way rounds to the same
'Double); otherwise worked out with twice the digits (MathLog) and rounded once, so the result is the nearest
'Double; where that is too close to call, the slow exact check decides (MathLogDecide).
Public Function Log(ByVal Number As Double) As Double
  Dim High As Double
  Dim Low As Double
  Dim Other As Double
  Dim Unsure As Boolean
  Dim Overflow As Boolean
  Dim Value As Double
  Dim Margin As Double

  If Not (Number > 0) Then Err.Raise 5
  Call MathLogQuick(Number, High, Low)
  If (High < 0) Then Margin = -High Else Margin = High
  Margin = (Margin * 2.710505431213761E-20)
  If (((High + (Low + Margin)) = High) And ((High + (Low - Margin)) = High)) Then
    Log = High
    Exit Function
  End If
  Call MathLog(Number, High, Low)
  If (High < 0) Then
    Value = -MathRound(-High, -Low, 0, Other, Unsure, Overflow)
    Other = -Other
  Else
    Value = MathRound(High, Low, 0, Other, Unsure, Overflow)
  End If
  If Unsure Then Value = MathLogDecide(Number, Value, Other)
  Log = Value
End Function

'Returns the sine of an angle in radians (VB6: Sin, a Double). From 2^63 up it is error 5, as in VB6 (whose
'processor gives up there). The library's errors are raised here, by the procedure the program calls (until 0.0.300
'a raise went up one level only).
Public Function Sin(ByVal Number As Double) As Double
  If Not ((Number < 9.2233720368547758E+18) And (Number > -9.2233720368547758E+18)) Then Err.Raise 5
  Sin = MathCircle(Number, 1)
End Function

'Returns the cosine of an angle in radians (VB6: Cos, a Double). From 2^63 up it is error 5 (VB6).
Public Function Cos(ByVal Number As Double) As Double
  If Not ((Number < 9.2233720368547758E+18) And (Number > -9.2233720368547758E+18)) Then Err.Raise 5
  Cos = MathCircle(Number, 2)
End Function

'Returns the tangent of an angle in radians (VB6: Tan, a Double). From 2^63 up it is error 5 (VB6).
Public Function Tan(ByVal Number As Double) As Double
  If Not ((Number < 9.2233720368547758E+18) And (Number > -9.2233720368547758E+18)) Then Err.Raise 5
  Tan = MathCircle(Number, 3)
End Function

'Returns the angle in radians whose tangent a number is, from -pi/2 to pi/2 (VB6: Atn, a Double). Near 0 a
'series; elsewhere the angle of a nearby point (1/2, 1, 3/2, or pi/2 less the angle of 1/x) and the series of
'what is left, worked out with extra digits (MathDivide).
Public Function Atn(ByVal Number As Double) As Double
  Dim Size As Double
  Dim BaseHigh As Double
  Dim BaseLow As Double
  Dim Top As Double
  Dim BottomHigh As Double
  Dim BottomLow As Double
  Dim High As Double
  Dim Low As Double
  Dim Square As Double
  Dim Series As Double
  Dim Sum As Double
  Dim Rest As Double

  If (Number < 0) Then Size = -Number Else Size = Number
  If (Size < 0.4375) Then
    High = Size
  ElseIf (Size > 1.152921504606847E+18) Then
    BaseHigh = 1.5707963267948966
    BaseLow = 6.123233995736766E-17
  Else
    If (Size < 0.6875) Then
      'Around 1/2: atn(x) = atn(1/2) + atn((2x - 1) / (2 + x)).
      BaseHigh = 0.46364760900080609
      BaseLow = 2.2698777452961687E-17
      Top = ((Size + Size) - 1)
      Call MathSum(2, Size, BottomHigh, BottomLow)
    ElseIf (Size < 1.1875) Then
      'Around 1: atn(x) = pi/4 + atn((x - 1) / (x + 1)).
      BaseHigh = 0.78539816339744828
      BaseLow = 3.061616997868383E-17
      Top = (Size - 1)
      Call MathSum(Size, 1, BottomHigh, BottomLow)
    ElseIf (Size < 2.4375) Then
      'Around 3/2: atn(x) = atn(3/2) + atn((2x - 3) / (2 + 3x)).
      BaseHigh = 0.98279372324732905
      BaseLow = 1.3903311031230998E-17
      Top = ((Size + Size) - 3)
      Call MathProduct(3, Size, BottomHigh, BottomLow)
      Call MathAddDouble(BottomHigh, BottomLow, 2, 0, BottomHigh, BottomLow)
    Else
      'Large: atn(x) = pi/2 - atn(1/x).
      BaseHigh = 1.5707963267948966
      BaseLow = 6.123233995736766E-17
      Top = -1
      BottomHigh = Size
    End If
    Call MathDivide(Top, 0, BottomHigh, BottomLow, High, Low)
  End If
  If (Size <= 1.152921504606847E+18) Then
    Square = (High * High)
    Series = MathAtnSeries(Square)
    Call MathSum(BaseHigh, High, Sum, Rest)
    Sum = (Sum + ((((Rest + BaseLow) + (High * (Square * Series))) + (Low * (1 - Square)))))
  Else
    Sum = BaseHigh
  End If
  If (Number < 0) Then Atn = -Sum Else Atn = Sum
End Function

'Returns a number to a power (VB6: X ^ Y, a Double): Y = 0 gives 1, also for X = 0 (VB6); 0 to a negative
'power is error 5, a negative number to a power that is not whole too; a result too large is error 6. Worked
'out as e^(Y * log X): first the quick way (MathLogQuick, MathExpQuick), which nearly always settles it; otherwise
'with twice the digits (MathLog, MathExp: at most about 2^-96 of it off) and rounded once
'(MathRound), so the result is the nearest Double. Where even that is too close to call, the power is exactly
'halfway between two Doubles or nearly so: MathIsHalfway tells exactly whether it is halfway (then the even one),
'and if not, the slow exact check decides (MathPowerDecide).
Private Function Power(ByVal Base As Double, ByVal Exponent As Double) As Double
  Dim Size As Double
  Dim Negative As Boolean
  Dim Half As Double
  Dim LogHigh As Double
  Dim LogLow As Double
  Dim High As Double
  Dim Low As Double
  Dim Total As Double
  Dim Shift As Long
  Dim Other As Double
  Dim Unsure As Boolean
  Dim Overflow As Boolean
  Dim Margin As Double

  If (Exponent = 0) Then
    Power = 1
    Exit Function
  End If
  If (Base = 0) Then
    If (Exponent < 0) Then Err.Raise 5
    Exit Function
  End If
  Size = Base
  If (Base < 0) Then
    If (FixDouble(Exponent) <> Exponent) Then Err.Raise 5
    Size = -Base
    'Odd whole powers keep the sign; from 2^53 up every Double is even.
    If ((Exponent < 9007199254740992#) And (Exponent > -9007199254740992#)) Then
      Half = (Exponent * 0.5)
      Negative = (FixDouble(Half) <> Half)
    End If
  End If
  If (Size = 1) Then
    If Negative Then Power = -1 Else Power = 1
    Exit Function
  End If
  If Not ((Exponent < 1E+19) And (Exponent > -1E+19)) Then
    'Then |Y * log X| is above 1100 (log X is at least 2^-53 away from 0): too large, or 0.
    If ((Size > 1) = (Exponent > 0)) Then Err.Raise 6
    Exit Function
  End If
  Call MathLogQuick(Size, LogHigh, LogLow)
  Call MathProduct(Exponent, LogHigh, High, Low)
  Low = (Low + (Exponent * LogLow))
  Total = (High + Low)
  Low = ((High - Total) + Low)
  High = Total
  'The quick way first: Y * log X is off by less than 2^-65.9 of it (MathLogQuick: 2^-66, and the product), so e^ of
  'it by less than |High| * 2^-64 of Total (Total below 2.02).
  If ((High < 709) And (High > -707)) Then
    If (High < 0) Then Margin = -High Else Margin = High
    If MathExpQuick(High, Low, (5.4210108624275222E-20 + (Margin * 5.4210108624275222E-20)), Total) Then
      If Negative Then Power = -Total Else Power = Total
      Exit Function
    End If
  End If
  Call MathLog(Size, LogHigh, LogLow)
  Call MathProduct(Exponent, LogHigh, High, Low)
  Low = (Low + (Exponent * LogLow))
  Total = (High + Low)
  Low = ((High - Total) + Low)
  High = Total
  If Not (High <= 709.78271289338397) Then Err.Raise 6
  If (High < -745.2) Then Exit Function
  Call MathExp(High, Low, High, Low, Shift)
  Total = MathRound(High, Low, Shift, Other, Unsure, Overflow)
  If Overflow Then Err.Raise 6
  If Unsure Then
    If MathIsHalfway(Size, Exponent, Total, Other) Then
      If ((MathBits(Total) And 1) <> 0) Then Total = Other
    Else
      Total = MathPowerDecide(Size, Exponent, Total, Other)
      If Not (Total <= 1.7976931348623157E+308) Then Err.Raise 6
    End If
  End If
  If Negative Then Power = -Total Else Power = Total
End Function

'Works out e^(High + Low) as MathExp does, the quick way (plain Doubles and one exact product), and returns True
'with the nearest Double in Value when that is sure: Total + Small is off by less than 2^-65 (Total from about 0.99
'to 2.02), and by less than Margin (at least 2^-64) with what High + Low itself is off, so when moving it that far
'either way rounds to the same Double, that Double is the nearest (rounding never goes backwards). Otherwise, and
'when the result would not be a normal number, it returns False and the caller takes the long way (MathExp).
Private Function MathExpQuick(ByVal High As Double, ByVal Low As Double, ByVal Margin As Double, ByRef Value As Double) As Boolean
  Dim Steps As Long
  Dim Index As Long
  Dim Shift As Long
  Dim Part As Double
  Dim Cut As Double
  Dim Sum As Double
  Dim Back As Double
  Dim Rest As Double
  Dim RestLow As Double
  Dim Series As Double
  Dim TableHigh As Double
  Dim TableLow As Double
  Dim Big As Double
  Dim TableTop As Double
  Dim TableBottom As Double
  Dim RestTop As Double
  Dim RestBottom As Double
  Dim ProductHigh As Double
  Dim ProductLow As Double
  Dim Lead As Double
  Dim Small As Double
  Dim Total As Double

  Steps = (High * 92.33248261689366)
  Index = (Steps And 63)
  Shift = ((Steps - Index) \ 64)
  If ((Shift < -1021) Or (Shift > 1022)) Then Exit Function
  'Rest + RestLow = High + Low - Steps * ln(2)/64 (Steps times the first two parts exact, two exact sums).
  Part = (High - (Steps * 0.010830424695996044))
  Cut = -(Steps * 2.5310172166025705E-13)
  Sum = (Part + Cut)
  Back = (Sum - Part)
  RestLow = ((Part - (Sum - Back)) + (Cut - Back))
  If (Low = 0) Then
    Rest = Sum
  Else
    Rest = (Sum + Low)
    Back = (Rest - Sum)
    RestLow = (RestLow + ((Sum - (Rest - Back)) + (Low - Back)))
  End If
  RestLow = (RestLow - (Steps * 6.251695855647999E-24))
  'e^(Rest + RestLow) - 1 - Rest = Rest^2 * (1/2 + Rest/6 + ... + Rest^5/7!) + RestLow * (1 + Rest), near enough.
  Series = ((Rest * Rest) * (0.5 + (Rest * (0.16666666666666666 + (Rest * (0.041666666666666664 + (Rest * (0.0083333333333333332 + _
    (Rest * (0.0013888888888888889 + (Rest * 0.00019841269841269841)))))))))))
  Series = (Series + (RestLow + (RestLow * Rest)))
  Call MathExpTable(Index, TableHigh, TableLow)
  'TableHigh * Rest exactly as ProductHigh + ProductLow (as MathProduct).
  Big = (134217729# * TableHigh)
  TableTop = (Big - (Big - TableHigh))
  TableBottom = (TableHigh - TableTop)
  Big = (134217729# * Rest)
  RestTop = (Big - (Big - Rest))
  RestBottom = (Rest - RestTop)
  ProductHigh = (TableHigh * Rest)
  ProductLow = (((((TableTop * RestTop) - ProductHigh) + (TableTop * RestBottom)) + (TableBottom * RestTop)) + (TableBottom * RestBottom))
  Lead = (TableHigh + ProductHigh)
  Small = (((TableHigh - Lead) + ProductHigh) + (ProductLow + ((TableHigh * Series) + (TableLow * (1 + Rest)))))
  Total = (Lead + Small)
  Small = ((Lead - Total) + Small)
  If ((Total + (Small + Margin)) <> Total) Then Exit Function
  If ((Total + (Small - Margin)) <> Total) Then Exit Function
  Value = (Total * MathTwo(Shift))
  MathExpQuick = True
End Function

'Works out e^(High + Low) (High from -745.2 to 709.79, Low much smaller) as (ValueHigh + ValueLow) * 2^Shift,
'ValueHigh + ValueLow from about 0.99 to 2 with twice the digits. High + Low is Steps * ln(2)/64 + r (ln(2)/64 in
'three parts, Steps times the first two exact), so e^(High + Low) = 2^(Steps \ 64) * 2^(Index / 64) * e^r with
'Index = Steps And 63 and r at most ln(2)/128: 2^(Index / 64) from a table (MathExpTable), e^r by its series to
'r^10, the terms to r^5 with twice the digits.
Private Sub MathExp(ByVal High As Double, ByVal Low As Double, ByRef ValueHigh As Double, ByRef ValueLow As Double, ByRef Shift As Long)
  Dim Steps As Long
  Dim Index As Long
  Dim Part As Double
  Dim Sum As Double
  Dim Rest As Double
  Dim RestHigh As Double
  Dim RestLow As Double
  Dim Tail As Double
  Dim SeriesHigh As Double
  Dim SeriesLow As Double
  Dim TableHigh As Double
  Dim TableLow As Double

  Steps = (High * 92.33248261689366)
  Part = (High - (Steps * 0.010830424695996044))
  Call MathSum(Part, -(Steps * 2.5310172166025705E-13), Sum, Rest)
  Rest = (Rest + (Low - (Steps * 6.251695855647999E-24)))
  RestHigh = (Sum + Rest)
  RestLow = ((Sum - RestHigh) + Rest)
  Index = (Steps And 63)
  Shift = ((Steps - Index) \ 64)
  'e^r - 1 = r * (1 + r * (1/2 + r * (1/6 + r * (1/24 + r * (1/120 + r * (1/720 + ... + r * 1/10!)))))).
  Tail = (0.001388888888888889 + (RestHigh * (0.0001984126984126984 + (RestHigh * (2.48015873015873E-05 + _
    (RestHigh * (2.7557319223985893E-06 + (RestHigh * 2.755731922398589E-07))))))))
  Call MathAddDouble(0.008333333333333333, 1.1564823173178714E-19, (RestHigh * Tail), 0, SeriesHigh, SeriesLow)
  Call MathTimes(SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow)
  Call MathAddDouble(0.041666666666666664, 2.3129646346357427E-18, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathTimes(SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow)
  Call MathAddDouble(0.16666666666666666, 9.25185853854297E-18, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathTimes(SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow)
  Call MathAddDouble(0.5, 0, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathTimes(SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow)
  Call MathAddDouble(1, 0, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathTimes(SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow)
  'e^(RestHigh + RestLow) - 1 = (e^RestHigh - 1) + RestLow * e^RestHigh (RestLow^2 is far too small to count).
  Call MathAddDouble(SeriesHigh, SeriesLow, (RestLow + (RestLow * SeriesHigh)), 0, SeriesHigh, SeriesLow)
  Call MathExpTable(Index, TableHigh, TableLow)
  Call MathMultiply(TableHigh, TableLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathAddDouble(TableHigh, TableLow, SeriesHigh, SeriesLow, ValueHigh, ValueLow)
End Sub

'Works out the natural logarithm of a number above 0 the quick way, as High + Low, off by less than 2^-66 of it.
'The number is m * 2^e with m from 1/sqrt(2) to sqrt(2) and c = Index / 128 the nearest point to m, so log(m) =
'log(c) + log(1 + r) with log(c) from a table (MathLogTable), r = (m - c) / c as Rest + RestLow (the remainder of
'the division exact) and log(1 + r) = r - r^2/2 + r^3/3 - ... to r^9 (r^2 exact); e * ln(2) in three parts.
Private Sub MathLogQuick(ByVal Number As Double, ByRef High As Double, ByRef Low As Double)
  Dim Bits As LongLong
  Dim Field As Long
  Dim Exponent As Long
  Dim Scaled As Double
  Dim Index As Long
  Dim Point As Double
  Dim Gap As Double
  Dim Rest As Double
  Dim Big As Double
  Dim Top As Double
  Dim Bottom As Double
  Dim RestLow As Double
  Dim SquareHigh As Double
  Dim SquareLow As Double
  Dim Series As Double
  Dim TableHigh As Double
  Dim TableLow As Double
  Dim Part As Double
  Dim Sum As Double
  Dim Back As Double
  Dim Half As Double
  Dim Small As Double

  Bits = MathBits(Number)
  Field = (Bits \ 4503599627370496)
  If (Field = 0) Then
    Bits = MathBits(Number * 18014398509481984#)
    Field = (Bits \ 4503599627370496)
    Exponent = -54
  End If
  Exponent = (Exponent + (Field - 1023))
  Scaled = MathFromBits((Bits And 4503599627370495) + 4607182418800017408)
  If (Scaled > 1.4142135623730951) Then
    Scaled = (Scaled * 0.5)
    Exponent = (Exponent + 1)
  End If
  Index = (Scaled * 128)
  Point = (Index * 0.0078125)
  Gap = (Scaled - Point)
  Rest = (Gap / Point)
  'The remainder Gap - Rest * Point exactly: Rest in two halves of 26 bits, each times Point (8 bits) exact.
  Big = (134217729# * Rest)
  Top = (Big - (Big - Rest))
  Bottom = (Rest - Top)
  RestLow = (((Gap - (Top * Point)) - (Bottom * Point)) / Point)
  SquareHigh = (Rest * Rest)
  SquareLow = ((((Top * Top) - SquareHigh) + ((Top * Bottom) * 2)) + (Bottom * Bottom))
  'r^3/3 - r^4/4 + ... + r^9/9 = r^3 * (1/3 - r/4 + r^2/5 - ... + r^6/9).
  Series = ((SquareHigh * Rest) * (0.33333333333333331 + (Rest * (-0.25 + (Rest * (0.20000000000000001 + (Rest * (-0.16666666666666666 + _
    (Rest * (0.14285714285714285 + (Rest * (-0.125 + (Rest * 0.1111111111111111)))))))))))))
  Call MathLogTable(Index, TableHigh, TableLow)
  'e * ln(2) + log(c) + Rest - Rest^2/2 with exact sums; what they leave out, and the small parts, go to Small.
  Part = (Exponent * 0.6931471805582987)
  Sum = (Part + TableHigh)
  Back = (Sum - Part)
  Small = ((Part - (Sum - Back)) + (TableHigh - Back))
  Part = Sum
  Sum = (Part + Rest)
  Back = (Sum - Part)
  Small = (Small + ((Part - (Sum - Back)) + (Rest - Back)))
  Half = -(SquareHigh * 0.5)
  Part = Sum
  Sum = (Part + Half)
  Back = (Sum - Part)
  Small = (Small + ((Part - (Sum - Back)) + (Half - Back)))
  'log(1 + Rest + RestLow) = log(1 + Rest) + RestLow * (1 - Rest), near enough.
  Small = ((Small + (((TableLow + (Exponent * 1.6465949582866463E-12)) + (Exponent * 3.061840736018652E-24)) + _
    ((RestLow * (1 - Rest)) - (SquareLow * 0.5)))) + Series)
  High = (Sum + Small)
  Low = ((Sum - High) + Small)
End Sub

'Works out the natural logarithm of a number above 0 with twice the digits: High + Low. The number is m * 2^e
'with m from 1/sqrt(2) to sqrt(2), and c = Index / 128 the nearest point to m, so log(m) = log(c) + log(m / c)
'with log(c) from a table (MathLogTable) and log(m / c) = 2 atanh(s), s = (m - c) / (m + c) at most 1/362:
'2s + 2s^3/3 + 2s^5/5 + ... to s^15, the terms to s^5 with twice the digits; e * ln(2) in three parts.
Private Sub MathLog(ByVal Number As Double, ByRef High As Double, ByRef Low As Double)
  Dim Bits As LongLong
  Dim Field As Long
  Dim Exponent As Long
  Dim Scaled As Double
  Dim Index As Long
  Dim Point As Double
  Dim BottomHigh As Double
  Dim BottomLow As Double
  Dim SHigh As Double
  Dim SLow As Double
  Dim SquareHigh As Double
  Dim SquareLow As Double
  Dim Tail As Double
  Dim SeriesHigh As Double
  Dim SeriesLow As Double
  Dim TableHigh As Double
  Dim TableLow As Double
  Dim Sum As Double
  Dim Rest As Double

  Bits = MathBits(Number)
  Field = (Bits \ 4503599627370496)
  If (Field = 0) Then
    Bits = MathBits(Number * 18014398509481984#)
    Field = (Bits \ 4503599627370496)
    Exponent = -54
  End If
  Exponent = (Exponent + (Field - 1023))
  Scaled = MathFromBits((Bits And 4503599627370495) + 4607182418800017408)
  If (Scaled > 1.4142135623730951) Then
    Scaled = (Scaled * 0.5)
    Exponent = (Exponent + 1)
  End If
  Index = (Scaled * 128)
  Point = (Index * 0.0078125)
  Call MathSum(Scaled, Point, BottomHigh, BottomLow)
  Call MathDivide((Scaled - Point), 0, BottomHigh, BottomLow, SHigh, SLow)
  Call MathMultiply(SHigh, SLow, SHigh, SLow, SquareHigh, SquareLow)
  '2 atanh(s) = s * (2 + s^2 * (2/3 + s^2 * (2/5 + s^2 * (2/7 + s^2 * (2/9 + ... + s^2 * 2/15))))).
  Tail = (0.2857142857142857 + (SquareHigh * (0.2222222222222222 + (SquareHigh * (0.18181818181818182 + _
    (SquareHigh * (0.15384615384615385 + (SquareHigh * 0.13333333333333333))))))))
  Call MathTimes(SquareHigh, SquareLow, Tail, SeriesHigh, SeriesLow)
  Call MathAddDouble(0.4, -2.2204460492503132E-17, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathMultiply(SquareHigh, SquareLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathAddDouble(0.6666666666666666, 3.700743415417188E-17, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathMultiply(SquareHigh, SquareLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathAddDouble(2, 0, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathMultiply(SHigh, SLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathLogTable(Index, TableHigh, TableLow)
  Call MathAddDouble(TableHigh, TableLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow)
  Call MathSum((Exponent * 0.6931471805582987), (Exponent * 1.6465949582866463E-12), Sum, Rest)
  Rest = (Rest + (Exponent * 3.061840736018652E-24))
  Call MathAddDouble(Sum, Rest, SeriesHigh, SeriesLow, High, Low)
End Sub

'Rounds (High + Low) * 2^Shift to the nearest Double, once, also below the normal numbers (High + Low from about
'0.99 to 2, with twice the digits). Sets Unsure when High + Low is so close to halfway between the result and its
'neighbour Other (within 2^-88 of it, more than MathLog and MathExp can be off) that the last bit is not sure,
'and Overflow at 2^1024 or more (the result is then 0).
Private Function MathRound(ByVal High As Double, ByVal Low As Double, ByVal Shift As Long, ByRef Other As Double, ByRef Unsure As Boolean, ByRef Overflow As Boolean) As Double
  Dim Total As Double
  Dim Magnitude As Long
  Dim Half As Double
  Dim Bound As Double
  Dim Value As Double
  Dim Big As Double
  Dim Nearest As Double
  Dim Rest As Double

  Total = (High + Low)
  Low = ((High - Total) + Low)
  High = Total
  Magnitude = (((MathBits(High) \ 4503599627370496) - 1023) + Shift)
  If (Magnitude >= 1024) Then
    Overflow = True
    Exit Function
  End If
  If (Magnitude >= -1022) Then
    If (Shift >= 1024) Then
      Value = ((High * 2) * MathTwo(Shift - 1))
    ElseIf (Shift <= -1022) Then
      Value = ((High * MathTwo(Shift + 54)) * 5.551115123125783E-17)
    Else
      Value = (High * MathTwo(Shift))
    End If
    Bound = (High * 3.2311742677852644E-27)
    Half = ((MathFromBits(MathBits(High) + 1) - High) * 0.5)
    If (((Low - Half) <= Bound) And ((Low - Half) >= -Bound)) Then
      Unsure = True
      Other = MathFromBits(MathBits(Value) + 1)
    Else
      Half = ((High - MathFromBits(MathBits(High) - 1)) * 0.5)
      If (((Low + Half) <= Bound) And ((Low + Half) >= -Bound)) Then
        Unsure = True
        Other = MathFromBits(MathBits(Value) - 1)
      End If
    End If
    MathRound = Value
    Exit Function
  End If
  'Below the normal numbers the steps are 2^-1074: High rounded to them once, then what is left (with Low) moves
  'it one step when it is more than half a step (2^-1021 here, all times 2^(Shift + 54)).
  Big = (High * MathTwo(Shift + 54))
  Nearest = (Big * 5.551115123125783E-17)
  Rest = ((Big - (Nearest * 18014398509481984#)) + (Low * MathTwo(Shift + 54)))
  Bound = (Big * 3.2311742677852644E-27)
  Value = Nearest
  If (Rest > 4.450147717014403E-308) Then
    Value = (Nearest + 4.94065645841247E-324)
  ElseIf (Rest < -4.450147717014403E-308) Then
    Value = (Nearest - 4.94065645841247E-324)
  End If
  If (((Rest - 4.450147717014403E-308) <= Bound) And ((Rest - 4.450147717014403E-308) >= -Bound)) Then
    Unsure = True
    Other = ((Nearest + (Nearest + 4.94065645841247E-324)) - Value)
  ElseIf (((Rest + 4.450147717014403E-308) <= Bound) And ((Rest + 4.450147717014403E-308) >= -Bound)) Then
    Unsure = True
    Other = ((Nearest + (Nearest - 4.94065645841247E-324)) - Value)
  End If
  MathRound = Value
End Function

'Returns whether Size ^ Exponent (Size above 0) is exactly halfway between the Doubles A and B (neighbours, A above
'0), with whole numbers only. Halfway points have an odd part of 54 bits or fewer, so Size must be a power of two,
'or t^(2^k) (t odd, at least 3) with Exponent = p / 2^k and t^p that halfway point's odd part: p at most 40, k at
'most 6.
Private Function MathIsHalfway(ByVal Size As Double, ByVal Exponent As Double, ByVal A As Double, ByVal B As Double) As Boolean
  Dim Odd As LongLong
  Dim Twos As Long
  Dim OddB As LongLong
  Dim TwosB As Long
  Dim Base As LongLong
  Dim BaseTwos As Long
  Dim Top As LongLong
  Dim TopTwos As Long
  Dim Roots As Long
  Dim Root As LongLong
  Dim Value As LongLong
  Dim Index As Long
  Dim High As Double
  Dim Low As Double

  'The halfway point as Odd * 2^Twos.
  If ((A = 0) Or (B = 0)) Then
    Call MathOddPart((A + B), Odd, Twos)
  Else
    Call MathOddPart(A, Odd, Twos)
    Call MathOddPart(B, OddB, TwosB)
    Do While (Twos > TwosB)
      Odd = (Odd * 2)
      Twos = (Twos - 1)
    Loop
    Do While (TwosB > Twos)
      OddB = (OddB * 2)
      TwosB = (TwosB - 1)
    Loop
    Odd = (Odd + OddB)
  End If
  Twos = (Twos - 1)
  Do While ((Odd And 1) = 0)
    Odd = (Odd \ 2)
    Twos = (Twos + 1)
  Loop
  Call MathOddPart(Size, Base, BaseTwos)
  If (Base = 1) Then
    If (Odd <> 1) Then Exit Function
    Call MathProduct(BaseTwos, Exponent, High, Low)
    MathIsHalfway = ((Low = 0) And (High = Twos))
    Exit Function
  End If
  If Not ((Exponent > 0) And (Exponent <= 40)) Then Exit Function
  Call MathOddPart(Exponent, Top, TopTwos)
  If (TopTwos < -6) Then Exit Function
  If (TopTwos < 0) Then
    Roots = -TopTwos
  Else
    Top = (Top * MathPowerWhole(TopTwos))
  End If
  Root = Base
  For Index = 1 To Roots
    Value = Sqr(Root)
    If ((Value * Value) > Root) Then Value = (Value - 1)
    If (((Value + 1) * (Value + 1)) <= Root) Then Value = (Value + 1)
    If ((Value * Value) <> Root) Then Exit Function
    Root = Value
  Next Index
  Value = 1
  For Index = 1 To CLng(Top)
    If (Value > (36028797018963968 \ Root)) Then Exit Function
    Value = (Value * Root)
  Next Index
  If (Value <> Odd) Then Exit Function
  MathIsHalfway = ((BaseTwos * CLng(Top)) = (Twos * CLng(MathPowerWhole(Roots))))
End Function

'Sets Odd * 2^Twos to a Double above 0, Odd odd.
Private Sub MathOddPart(ByVal Number As Double, ByRef Odd As LongLong, ByRef Twos As Long)
  Dim Bits As LongLong
  Dim Field As Long

  Bits = MathBits(Number)
  Field = (Bits \ 4503599627370496)
  Odd = (Bits And 4503599627370495)
  If (Field = 0) Then
    Twos = -1074
  Else
    Odd = (Odd + 4503599627370496)
    Twos = (Field - 1075)
  End If
  Do While ((Odd And 1) = 0)
    Odd = (Odd \ 2)
    Twos = (Twos + 1)
  Loop
End Sub

'The slow, exact check, used only when the fast steps cannot tell which way to round (MathRound's Unsure): the
'value is worked out again with numbers of 336 bits after the point (MathWide...), less than 2^-250 of it off,
'and compared with the halfway point between the two Doubles it lies between. The compiler does the very same
'whole-number steps for a ^ constant (compiler\modFloat.bas, WideDecide), so both pick the same Double.
'
'A wide number is a fixed-point number never below 0 in 13 pieces of 28 bits (LongLong): Piece(0) the whole
'part, Piece(1) the first 28 bits after the point, Piece(12) the last. Every step is exact whole-number arithmetic
'on the number times 2^336, rounded down where bits fall off.

'Returns Value or Other (two neighbouring Doubles, at least 0, or 2^1024 written as the infinite Double) whichever
'is nearer to Wide * 2^Scaling. Where even the exact steps cannot tell (closer than 2^-200 of it to halfway), Value.
'The published worst cases of exp and log (Lefevre and Muller) are far from that: about 2^-158 at the closest.
Private Function MathWideDecide(Wide() As LongLong, ByVal Scaling As Long, ByVal Value As Double, ByVal Other As Double) As Double
  Dim Twice(0 To 12) As LongLong
  Dim Sum(0 To 12) As LongLong
  Dim Part(0 To 12) As LongLong
  Dim Margin(0 To 12) As LongLong
  Dim Larger As Double
  Dim Smaller As Double

  MathWideDecide = Value
  If (Value > Other) Then
    Larger = Value
    Smaller = Other
  Else
    Larger = Other
    Smaller = Value
  End If
  'Twice the value against Value + Other (twice the halfway point), both times 2^-Scaling.
  Call MathWideCopy(Twice, Wide)
  Call MathWideAdd(Twice, Wide)
  Call MathWideFromDouble(Sum, Value, -Scaling)
  Call MathWideFromDouble(Part, Other, -Scaling)
  Call MathWideAdd(Sum, Part)
  Call MathWideCopy(Margin, Wide)
  Call MathWideShiftDown(Margin, 199)
  Call MathWideCopy(Part, Sum)
  Call MathWideAdd(Part, Margin)
  If (MathWideCompare(Twice, Part) > 0) Then
    MathWideDecide = Larger
    Exit Function
  End If
  Call MathWideCopy(Part, Twice)
  Call MathWideAdd(Part, Margin)
  If (MathWideCompare(Part, Sum) < 0) Then MathWideDecide = Smaller
End Function

'Sets Wide and Scaling to e^Number (Number from -745.2 to 709.79) as Wide * 2^Scaling, Wide from 1 to 2.
Private Sub MathWideExpOf(ByVal Number As Double, Wide() As LongLong, ByRef Scaling As Long)
  Dim Size(0 To 12) As LongLong

  If (Number < 0) Then
    Call MathWideFromDouble(Size, -Number, 0)
  Else
    Call MathWideFromDouble(Size, Number, 0)
  End If
  Call MathWideExp(Size, (Number < 0), Wide, Scaling)
End Sub

'Sets Wide and Scaling to e^Size (e^-Size when Negative), Size at most 746, as Wide * 2^Scaling with Wide from 1 to
'2: Size is Steps * ln(2) + r with r from 0 to ln(2) (Steps found exactly), e^r = (e^(r / 2^10))^(2^10) with
'e^(r / 2^10) by its series to the 25th power. Off by less than 2^-320 of it.
Private Sub MathWideExp(Size() As LongLong, ByVal Negative As Boolean, Wide() As LongLong, ByRef Scaling As Long)
  Dim Two(0 To 12) As LongLong
  Dim Whole(0 To 12) As LongLong
  Dim Rest(0 To 12) As LongLong
  Dim Term(0 To 12) As LongLong
  Dim Product(0 To 12) As LongLong
  Dim Steps As Long
  Dim Index As Long

  Call MathWideLn2(Two)
  'Steps * ln(2) at most Size, and (Steps + 1) * ln(2) above it; when Negative, Steps * ln(2) at least Size and
  '(Steps - 1) * ln(2) below it.
  Steps = Int((Size(0) + (Size(1) * 3.7252902984619141E-09)) * 1.4426950408889634)
  Call MathWideCopy(Whole, Two)
  Call MathWideMultiplySmall(Whole, Steps)
  Do While (MathWideCompare(Whole, Size) > 0)
    Steps = (Steps - 1)
    Call MathWideSubtract(Whole, Two)
  Loop
  Do
    Call MathWideCopy(Rest, Whole)
    Call MathWideAdd(Rest, Two)
    If (MathWideCompare(Rest, Size) > 0) Then Exit Do
    Steps = (Steps + 1)
    Call MathWideCopy(Whole, Rest)
  Loop
  If Negative Then
    If (MathWideCompare(Whole, Size) < 0) Then
      Steps = (Steps + 1)
      Call MathWideAdd(Whole, Two)
    End If
    Call MathWideCopy(Rest, Whole)
    Call MathWideSubtract(Rest, Size)
    Scaling = -Steps
  Else
    Call MathWideCopy(Rest, Size)
    Call MathWideSubtract(Rest, Whole)
    Scaling = Steps
  End If
  Call MathWideShiftDown(Rest, 10)
  Call MathWideSet(Wide, 1)
  Call MathWideSet(Term, 1)
  For Index = 1 To 25
    Call MathWideMultiply(Term, Rest, Product)
    Call MathWideCopy(Term, Product)
    Call MathWideDivideSmall(Term, Index)
    Call MathWideAdd(Wide, Term)
  Next Index
  For Index = 1 To 10
    Call MathWideMultiply(Wide, Wide, Product)
    Call MathWideCopy(Wide, Product)
  Next Index
End Sub

'Sets Wide to the size of the natural logarithm of a number above 0 (and Negative when the logarithm is below 0).
'The number is m * 2^e with m from 1/sqrt(2) to sqrt(2) as in MathLog; log(m) from MathLog is made exact to far
'beyond its own digits by two Newton steps, y + m * e^-y - 1 (for log(m) below 0, a = -log(m): a + 1 - m * e^a);
'then e * ln(2) is added. Off by less than 2^-310: less than 2^-250 of it, as the logarithm of a Double other than
'1 is at least 2^-54 in size.
Private Sub MathWideLog(ByVal Number As Double, Wide() As LongLong, ByRef Negative As Boolean)
  Dim Bits As LongLong
  Dim Field As Long
  Dim Exponent As Long
  Dim Scaled As Double
  Dim High As Double
  Dim Low As Double
  Dim Below As Boolean
  Dim Part(0 To 12) As LongLong
  Dim Rise(0 To 12) As LongLong
  Dim Product(0 To 12) As LongLong
  Dim Scaling As Long
  Dim Pass As Long

  Bits = MathBits(Number)
  Field = (Bits \ 4503599627370496)
  If (Field = 0) Then
    Bits = MathBits(Number * 18014398509481984#)
    Field = (Bits \ 4503599627370496)
    Exponent = -54
  End If
  Exponent = (Exponent + (Field - 1023))
  Scaled = MathFromBits((Bits And 4503599627370495) + 4607182418800017408)
  If (Scaled > 1.4142135623730951) Then
    Scaled = (Scaled * 0.5)
    Exponent = (Exponent + 1)
  End If
  Call MathLog(Scaled, High, Low)
  Call MathWideSet(Wide, 0)
  If (High <> 0) Then
    'y (or a) from High + Low, then the Newton steps.
    Below = (High < 0)
    If Below Then
      High = -High
      Low = -Low
    End If
    Call MathWideFromDouble(Wide, High, 0)
    If (Low < 0) Then
      Call MathWideFromDouble(Part, -Low, 0)
      Call MathWideSubtract(Wide, Part)
    Else
      Call MathWideFromDouble(Part, Low, 0)
      Call MathWideAdd(Wide, Part)
    End If
    For Pass = 1 To 2
      Call MathWideExp(Wide, Not Below, Rise, Scaling)
      Call MathWideFromDouble(Part, Scaled, 0)
      Call MathWideMultiply(Part, Rise, Product)
      If (Scaling < 0) Then
        Call MathWideShiftDown(Product, -Scaling)
      ElseIf (Scaling > 0) Then
        Call MathWideShiftUp(Product, Scaling)
      End If
      'Product is m * e^-y (or m * e^a), near 1.
      Call MathWideSet(Part, 1)
      If ((MathWideCompare(Product, Part) >= 0) <> Below) Then
        'y + (Product - 1), or a + (1 - Product): the step adds.
        If Below Then
          Call MathWideSubtract(Part, Product)
          Call MathWideAdd(Wide, Part)
        Else
          Call MathWideSubtract(Product, Part)
          Call MathWideAdd(Wide, Product)
        End If
      Else
        If Below Then
          Call MathWideSubtract(Product, Part)
          Call MathWideSubtract(Wide, Product)
        Else
          Call MathWideSubtract(Part, Product)
          Call MathWideSubtract(Wide, Part)
        End If
      End If
    Next Pass
  End If
  'Then e * ln(2): log(m) is below ln(2) / 2, so the sign is e's when e is not 0.
  Negative = Below
  If (Exponent = 0) Then Exit Sub
  Call MathWideLn2(Rise)
  If (Exponent > 0) Then
    Call MathWideMultiplySmall(Rise, Exponent)
  Else
    Call MathWideMultiplySmall(Rise, -Exponent)
  End If
  If (Below = (Exponent < 0)) Then
    Call MathWideAdd(Wide, Rise)
  Else
    Call MathWideSubtract(Rise, Wide)
    Call MathWideCopy(Wide, Rise)
  End If
  Negative = (Exponent < 0)
End Sub

'Returns Value or Other, whichever is nearer to e^Number (MathRound was not sure).
Private Function MathExpDecide(ByVal Number As Double, ByVal Value As Double, ByVal Other As Double) As Double
  Dim Wide(0 To 12) As LongLong
  Dim Scaling As Long

  Call MathWideExpOf(Number, Wide, Scaling)
  MathExpDecide = MathWideDecide(Wide, Scaling, Value, Other)
End Function

'Returns Value or Other (both of the logarithm's sign), whichever is nearer to log(Number).
Private Function MathLogDecide(ByVal Number As Double, ByVal Value As Double, ByVal Other As Double) As Double
  Dim Wide(0 To 12) As LongLong
  Dim Negative As Boolean

  Call MathWideLog(Number, Wide, Negative)
  If Negative Then
    MathLogDecide = -MathWideDecide(Wide, 0, -Value, -Other)
  Else
    MathLogDecide = MathWideDecide(Wide, 0, Value, Other)
  End If
End Function

'Returns Value or Other (above 0), whichever is nearer to Size ^ Exponent (Size above 0): Exponent * log(Size)
'exactly enough (Exponent is cut to 28 bits before the point and the product moved back), then e to it.
Private Function MathPowerDecide(ByVal Size As Double, ByVal Exponent As Double, ByVal Value As Double, ByVal Other As Double) As Double
  Dim Wide(0 To 12) As LongLong
  Dim Factor(0 To 12) As LongLong
  Dim Product(0 To 12) As LongLong
  Dim Negative As Boolean
  Dim Bits As LongLong
  Dim Field As Long
  Dim Shift As Long
  Dim Scaling As Long

  Call MathWideLog(Size, Wide, Negative)
  Bits = (MathBits(Exponent) And 9223372036854775807)
  Field = (Bits \ 4503599627370496)
  If (Field = 0) Then Field = 1
  'Exponent is below 2^(Field - 1022); times 2^-Shift it is below 2^28.
  Shift = ((Field - 1022) - 28)
  If (Shift < 0) Then Shift = 0
  If (Exponent < 0) Then
    Call MathWideFromDouble(Factor, -Exponent, -Shift)
  Else
    Call MathWideFromDouble(Factor, Exponent, -Shift)
  End If
  Call MathWideMultiply(Wide, Factor, Product)
  Call MathWideShiftUp(Product, Shift)
  Call MathWideExp(Product, (Negative <> (Exponent < 0)), Wide, Scaling)
  MathPowerDecide = MathWideDecide(Wide, Scaling, Value, Other)
End Function

'Sets a wide number to ln(2), rounded down.
Private Sub MathWideLn2(Wide() As LongLong)
  Wide(0) = 0
  Wide(1) = 186065279
  Wide(2) = 131190649
  Wide(3) = 180133435
  Wide(4) = 60294130
  Wide(5) = 258667535
  Wide(6) = 54732402
  Wide(7) = 160129752
  Wide(8) = 168630107
  Wide(9) = 146452386
  Wide(10) = 199735414
  Wide(11) = 34004666
  Wide(12) = 211309973
End Sub

'Sets a wide number to a whole number (0 or above).
Private Sub MathWideSet(Wide() As LongLong, ByVal Whole As Long)
  Dim Index As Long

  Wide(0) = Whole
  For Index = 1 To 12
    Wide(Index) = 0
  Next Index
End Sub

'Copies a wide number.
Private Sub MathWideCopy(Target() As LongLong, Source() As LongLong)
  Dim Index As Long

  For Index = 0 To 12
    Target(Index) = Source(Index)
  Next Index
End Sub

'Sets a wide number to Number * 2^Scaling (Number at least 0; the infinite Double counts as 2^1024), rounded down.
Private Sub MathWideFromDouble(Wide() As LongLong, ByVal Number As Double, ByVal Scaling As Long)
  Dim Bits As LongLong
  Dim Field As Long
  Dim Mantissa As LongLong
  Dim Place As Long
  Dim Count As Long
  Dim Index As Long

  Call MathWideSet(Wide, 0)
  Bits = MathBits(Number)
  Field = (Bits \ 4503599627370496)
  Mantissa = (Bits And 4503599627370495)
  If (Field = 0) Then
    Place = -1074
  Else
    Mantissa = (Mantissa + 4503599627370496)
    Place = (Field - 1075)
  End If
  'The number times 2^336 is Mantissa * 2^Place.
  Place = ((Place + Scaling) + 336)
  Do While ((Place < 0) And (Mantissa > 0))
    Count = -Place
    If (Count > 28) Then Count = 28
    Mantissa = (Mantissa \ MathPowerWhole(Count))
    Place = (Place + Count)
  Loop
  If (Mantissa = 0) Then Exit Sub
  If (Place >= 336) Then
    'A whole number: all of it in the whole part.
    Wide(0) = (Mantissa * MathPowerWhole(Place - 336))
    Exit Sub
  End If
  Index = (12 - (Place \ 28))
  Count = (Place Mod 28)
  Wide(Index) = ((Mantissa And (MathPowerWhole(28 - Count) - 1)) * MathPowerWhole(Count))
  Mantissa = (Mantissa \ MathPowerWhole(28 - Count))
  Do While (Mantissa > 0)
    Index = (Index - 1)
    If (Index = 0) Then
      Wide(0) = Mantissa
      Exit Sub
    End If
    Wide(Index) = (Mantissa And 268435455)
    Mantissa = (Mantissa \ 268435456)
  Loop
End Sub

'Adds B to A.
Private Sub MathWideAdd(A() As LongLong, B() As LongLong)
  Dim Index As Long
  Dim Carry As LongLong

  For Index = 12 To 1 Step -1
    A(Index) = ((A(Index) + B(Index)) + Carry)
    Carry = (A(Index) \ 268435456)
    A(Index) = (A(Index) And 268435455)
  Next Index
  A(0) = ((A(0) + B(0)) + Carry)
End Sub

'Subtracts B from A (A is not below B).
Private Sub MathWideSubtract(A() As LongLong, B() As LongLong)
  Dim Index As Long
  Dim Borrow As LongLong

  For Index = 12 To 1 Step -1
    A(Index) = ((A(Index) - B(Index)) - Borrow)
    If (A(Index) < 0) Then
      A(Index) = (A(Index) + 268435456)
      Borrow = 1
    Else
      Borrow = 0
    End If
  Next Index
  A(0) = ((A(0) - B(0)) - Borrow)
End Sub

'Returns -1, 0 or 1 as A is below, equal to or above B.
Private Function MathWideCompare(A() As LongLong, B() As LongLong) As Long
  Dim Index As Long

  For Index = 0 To 12
    If (A(Index) <> B(Index)) Then
      If (A(Index) < B(Index)) Then MathWideCompare = -1 Else MathWideCompare = 1
      Exit Function
    End If
  Next Index
End Function

'Sets Product to A * B, rounded down: every piece times every piece (each below 2^56, the whole parts small), the
'sums carried from the lowest place up, then the places below the last piece dropped.
Private Sub MathWideMultiply(A() As LongLong, B() As LongLong, Product() As LongLong)
  Dim Sums(0 To 24) As LongLong
  Dim Index As Long
  Dim Other As Long
  Dim Carry As LongLong

  For Index = 0 To 12
    For Other = 0 To 12
      Sums(Index + Other) = (Sums(Index + Other) + (A(Index) * B(Other)))
    Next Other
  Next Index
  For Index = 24 To 1 Step -1
    Sums(Index) = (Sums(Index) + Carry)
    Carry = (Sums(Index) \ 268435456)
    Sums(Index) = (Sums(Index) And 268435455)
  Next Index
  Product(0) = (Sums(0) + Carry)
  For Index = 1 To 12
    Product(Index) = Sums(Index)
  Next Index
End Sub

'Multiplies a wide number by a whole number from 0 to 2^28.
Private Sub MathWideMultiplySmall(Wide() As LongLong, ByVal Factor As Long)
  Dim Index As Long
  Dim Carry As LongLong

  For Index = 12 To 1 Step -1
    Wide(Index) = ((Wide(Index) * Factor) + Carry)
    Carry = (Wide(Index) \ 268435456)
    Wide(Index) = (Wide(Index) And 268435455)
  Next Index
  Wide(0) = ((Wide(0) * Factor) + Carry)
End Sub

'Divides a wide number by a whole number from 1 to 2^28, rounded down.
Private Sub MathWideDivideSmall(Wide() As LongLong, ByVal Divisor As Long)
  Dim Index As Long
  Dim Rest As LongLong
  Dim Value As LongLong

  For Index = 0 To 12
    Value = ((Rest * 268435456) + Wide(Index))
    Wide(Index) = (Value \ Divisor)
    Rest = (Value - (Wide(Index) * Divisor))
  Next Index
End Sub

'Divides a wide number by 2^Count, rounded down.
Private Sub MathWideShiftDown(Wide() As LongLong, ByVal Count As Long)
  Dim Part As Long

  Do While (Count > 0)
    Part = Count
    If (Part > 28) Then Part = 28
    Call MathWideDivideSmall(Wide, CLng(MathPowerWhole(Part)))
    Count = (Count - Part)
  Loop
End Sub

'Multiplies a wide number by 2^Count.
Private Sub MathWideShiftUp(Wide() As LongLong, ByVal Count As Long)
  Dim Part As Long

  Do While (Count > 0)
    Part = Count
    If (Part > 28) Then Part = 28
    Call MathWideMultiplySmall(Wide, CLng(MathPowerWhole(Part)))
    Count = (Count - Part)
  Loop
End Sub

'Sets High + Low to log(Index / 128) with twice the digits (Index 90 to 181).
Private Sub MathLogTable(ByVal Index As Long, ByRef High As Double, ByRef Low As Double)
  Select Case Index
    Case 90
      High = -0.3522205935893521
      Low = -5.7233316949182485E-18
    Case 91
      High = -0.34117075740276714
      Low = 1.9366790062602867E-17
    Case 92
      High = -0.33024168687057687
      Low = 1.0828321637483858E-17
    Case 93
      High = -0.3194307707663612
      Low = -1.354256857264811E-18
    Case 94
      High = -0.3087354816496133
      Low = 1.6199186085148102E-17
    Case 95
      High = -0.29815337231907635
      Low = 1.720695867445866E-17
    Case 96
      High = -0.2876820724517809
      Low = -2.607160616442564E-17
    Case 97
      High = -0.27731928541623435
      Low = 7.44528405583513E-18
    Case 98
      High = -0.26706278524904525
      Low = 7.32891532732017E-18
    Case 99
      High = -0.2569104137850272
      Low = -2.502843296152504E-17
    Case 100
      High = -0.24686007793152578
      Low = -1.361743371748368E-17
    Case 101
      High = -0.2369097470783577
      Low = -1.9682402978398164E-18
    Case 102
      High = -0.22705745063534608
      Low = -9.551415762738488E-18
    Case 103
      High = -0.2173012756899814
      Low = -1.6168452453763015E-18
    Case 104
      High = -0.2076393647782445
      Low = -1.2053243216686129E-17
    Case 105
      High = -0.1980699137620938
      Low = -3.742843482461439E-18
    Case 106
      High = -0.18859116980755003
      Low = 7.432164219196925E-18
    Case 107
      High = -0.179201429457711
      Low = 1.0785017454858423E-17
    Case 108
      High = -0.16989903679539747
      Low = 4.868008764439071E-19
    Case 109
      High = -0.16068238169047347
      Low = 3.650183553047837E-18
    Case 110
      High = -0.15154989812720093
      Low = -5.1669593684615594E-18
    Case 111
      High = -0.14250006260728304
      Low = 9.926388234225749E-18
    Case 112
      High = -0.13353139262452263
      Low = 3.664457663660085E-18
    Case 113
      High = -0.1246424452072766
      Low = 5.808912678940971E-18
    Case 114
      High = -0.1158318155251217
      Low = -4.338484369808096E-18
    Case 115
      High = -0.1070981355563671
      Low = 1.73705104015906E-18
    Case 116
      High = -0.09844007281325252
      Low = 4.439009633675136E-18
    Case 117
      High = -0.08985632912186105
      Low = 6.273760163689594E-19
    Case 118
      High = -0.0813456394539524
      Low = -5.07707635593117E-18
    Case 119
      High = -0.07290677080808779
      Low = 6.306860257532778E-18
    Case 120
      High = -0.06453852113757118
      Low = 6.470486661692933E-18
    Case 121
      High = -0.05623971832287608
      Low = 3.2835149805605613E-18
    Case 122
      High = -0.048009219186360606
      Low = -1.4390903347292205E-18
    Case 123
      High = -0.039845908547199674
      Low = 3.129547680315208E-18
    Case 124
      High = -0.0317486983145803
      Low = -3.0382263084680858E-18
    Case 125
      High = -0.023716526617316044
      Low = 1.5774243488668215E-18
    Case 126
      High = -0.015748356968139168
      Low = -1.0021578630528974E-18
    Case 127
      High = -0.007843177461025893
      Low = -2.764708154124904E-19
    Case 128
      High = 0
      Low = 0
    Case 129
      High = 0.007782140442054949
      Low = -1.2819179123343845E-20
    Case 130
      High = 0.015504186535965254
      Low = -3.278321022892429E-19
    Case 131
      High = 0.02316705928153438
      Low = -1.1769544932063305E-18
    Case 132
      High = 0.030771658666753687
      Low = 1.0431732029005968E-18
    Case 133
      High = 0.0383188643021366
      Low = -2.357996157351286E-18
    Case 134
      High = 0.0458095360312942
      Low = 1.902959866474257E-18
    Case 135
      High = 0.053244514518812285
      Low = -1.665575816973663E-18
    Case 136
      High = 0.06062462181643484
      Low = 2.6424025938726934E-18
    Case 137
      High = 0.06795066190850775
      Low = -1.2802141240611733E-18
    Case 138
      High = 0.07522342123758753
      Low = -5.930604196293241E-18
    Case 139
      High = 0.08244366921107459
      Low = 5.700437773813987E-18
    Case 140
      High = 0.08961215868968714
      Low = -5.4268129336647135E-18
    Case 141
      High = 0.09672962645855111
      Low = -5.597397486289965E-19
    Case 142
      High = 0.10379679368164356
      Low = 5.47772415726659E-18
    Case 143
      High = 0.11081436634029011
      Low = 1.183748342825649E-18
    Case 144
      High = 0.11778303565638346
      Low = -1.1971685747593677E-18
    Case 145
      High = 0.12470347850095724
      Low = -4.6522609636496624E-18
    Case 146
      High = 0.13157635778871926
      Low = 1.1123000879729588E-17
    Case 147
      High = 0.13840232285911913
      Low = 4.447777301357527E-18
    Case 148
      High = 0.1451820098444979
      Low = 8.242418783022475E-18
    Case 149
      High = 0.15191604202584197
      Low = 6.4838631244022194E-18
    Case 150
      High = 0.15860503017663857
      Low = 1.1257003872182592E-17
    Case 151
      High = 0.16524957289530717
      Low = -1.0094935622322628E-17
    Case 152
      High = 0.17185025692665923
      Low = -6.0224538210113705E-18
    Case 153
      High = 0.1784076574728183
      Low = -1.2432553788701131E-17
    Case 154
      High = 0.184922338494012
      Low = 3.0236614153574064E-18
    Case 155
      High = 0.19139485299962947
      Low = -1.2129496905792884E-17
    Case 156
      High = 0.19782574332991987
      Low = 1.2821194372980142E-17
    Case 157
      High = 0.2042155414286909
      Low = 2.7338281018722773E-18
    Case 158
      High = 0.21056476910734964
      Low = -4.249405314729895E-18
    Case 159
      High = 0.21687393830061436
      Low = 4.551026193234283E-18
    Case 160
      High = 0.22314355131420976
      Low = -9.091270597324799E-18
    Case 161
      High = 0.22937410106484582
      Low = 9.927671823978025E-18
    Case 162
      High = 0.2355660713127669
      Low = -2.3943371495187355E-18
    Case 163
      High = 0.24171993688714516
      Low = 8.900990022166643E-18
    Case 164
      High = 0.24783616390458127
      Low = -1.2432209578702523E-17
    Case 165
      High = 0.25391520998096345
      Low = -8.048097394424201E-18
    Case 166
      High = 0.25995752443692605
      Low = 2.069806938978935E-17
    Case 167
      High = 0.26596354849713794
      Low = 5.3393802761314314E-18
    Case 168
      High = 0.27193371548364176
      Low = 7.83319637697442E-19
    Case 169
      High = 0.2778684510034563
      Low = -9.16018294909263E-19
    Case 170
      High = 0.2837681731306446
      Low = -2.032665581126656E-17
    Case 171
      High = 0.28963329258304266
      Low = 2.0535953219858174E-17
    Case 172
      High = 0.2954642128938359
      Low = -2.16461086040599E-17
    Case 173
      High = 0.3012613305781618
      Low = -9.048511144048564E-18
    Case 174
      High = 0.3070250352949119
      Low = -1.2319916200101964E-17
    Case 175
      High = 0.3127557100038969
      Low = -1.451808353098951E-17
    Case 176
      High = 0.3184537311185346
      Low = 2.7114779367326236E-17
    Case 177
      High = 0.324119468654212
      Low = -7.958214381893813E-18
    Case 178
      High = 0.329753286372468
      Low = 2.122020616196946E-18
    Case 179
      High = 0.3353555419211378
      Low = 1.834564437059473E-17
    Case 180
      High = 0.3409265869705932
      Low = 1.7467136443544747E-17
    Case Else
      High = 0.34646676734620857
      Low = 1.028583585496265E-17
  End Select
End Sub

'Sets High + Low to 2^(Index / 64) with twice the digits (Index 0 to 63).
Private Sub MathExpTable(ByVal Index As Long, ByRef High As Double, ByRef Low As Double)
  Select Case Index
    Case 0
      High = 1
      Low = 0
    Case 1
      High = 1.0108892860517005
      Low = -1.5234778603368577E-17
    Case 2
      High = 1.0218971486541166
      Low = 5.109225028973444E-17
    Case 3
      High = 1.0330248790212284
      Low = 7.600838874027088E-18
    Case 4
      High = 1.0442737824274138
      Low = 8.551889705537965E-17
    Case 5
      High = 1.0556451783605572
      Low = 1.759325738772092E-18
    Case 6
      High = 1.0671404006768237
      Low = -7.899853966841582E-17
    Case 7
      High = 1.0787607977571199
      Low = -6.656660436056593E-17
    Case 8
      High = 1.0905077326652577
      Low = -3.046782079812471E-17
    Case 9
      High = 1.102382583307841
      Low = 5.2660368715706944E-17
    Case 10
      High = 1.1143867425958924
      Low = 1.0410278456845571E-16
    Case 11
      High = 1.1265216186082418
      Low = 5.165856758795457E-17
    Case 12
      High = 1.1387886347566916
      Low = 8.912812676025408E-17
    Case 13
      High = 1.1511892299529827
      Low = 3.250710218863827E-17
    Case 14
      High = 1.1637248587775775
      Low = 3.8292048369240935E-17
    Case 15
      High = 1.1763969916502812
      Low = 5.554203254218079E-17
    Case 16
      High = 1.189207115002721
      Low = 3.982015231465646E-17
    Case 17
      High = 1.202156731452703
      Low = 6.644981499252301E-17
    Case 18
      High = 1.215247359980469
      Low = -7.712630692681488E-17
    Case 19
      High = 1.22848053610687
      Low = -1.89878163130253E-17
    Case 20
      High = 1.241857812073484
      Low = 4.658027591836937E-17
    Case 21
      High = 1.255380757024691
      Low = -6.7113898212968784E-18
    Case 22
      High = 1.2690509571917332
      Low = 2.667932131342186E-18
    Case 23
      High = 1.2828700160787783
      Low = 1.713594918243561E-17
    Case 24
      High = 1.2968395546510096
      Low = 2.5382502794888315E-17
    Case 25
      High = 1.3109612115247644
      Low = -7.181536135519454E-17
    Case 26
      High = 1.3252366431597413
      Low = -2.8587312100388614E-17
    Case 27
      High = 1.339667524053303
      Low = 8.927282594831732E-17
    Case 28
      High = 1.3542555469368927
      Low = 7.70094837980299E-17
    Case 29
      High = 1.3690024229745905
      Low = 9.593797919118849E-17
    Case 30
      High = 1.383909881963832
      Low = -6.770511658794786E-17
    Case 31
      High = 1.3989796725383112
      Low = -9.614213209051323E-17
    Case 32
      High = 1.4142135623730951
      Low = -9.667293313452913E-17
    Case 33
      High = 1.42961333839197
      Low = -1.2031642489053655E-17
    Case 34
      High = 1.4451808069770467
      Low = -3.0237581349939873E-17
    Case 35
      High = 1.460917794180647
      Low = -5.600377186075216E-17
    Case 36
      High = 1.4768261459394993
      Low = -3.483994556892796E-17
    Case 37
      High = 1.4929077282912648
      Low = 1.4192920154284036E-17
    Case 38
      High = 1.5091644275934228
      Low = -1.016455327754295E-16
    Case 39
      High = 1.5255981507445384
      Low = -1.1024941712342561E-16
    Case 40
      High = 1.5422108254079407
      Low = 7.949834809697621E-17
    Case 41
      High = 1.559004400237837
      Low = 3.7812070533575275E-17
    Case 42
      High = 1.5759808451078865
      Low = -1.0136916471278304E-17
    Case 43
      High = 1.593142151342267
      Low = -1.0094406542311964E-16
    Case 44
      High = 1.6104903319492543
      Low = 2.4707192569797888E-17
    Case 45
      High = 1.6280274218573478
      Low = -6.712955084707084E-17
    Case 46
      High = 1.645755478153965
      Low = -1.0125679913674773E-16
    Case 47
      High = 1.6636765803267364
      Low = 5.8909926967131E-17
    Case 48
      High = 1.681792830507429
      Low = 8.199010020581497E-17
    Case 49
      High = 1.7001063537185235
      Low = -8.0237193703977E-18
    Case 50
      High = 1.718619298122478
      Low = -1.851380418263111E-17
    Case 51
      High = 1.7373338352737062
      Low = 3.164389299292957E-17
    Case 52
      High = 1.7562521603732995
      Low = 2.960140695448873E-17
    Case 53
      High = 1.7753764925265212
      Low = 6.429731796556572E-17
    Case 54
      High = 1.7947090750031072
      Low = 1.8227458427912087E-17
    Case 55
      High = 1.8142521755003989
      Low = -9.969531538920349E-17
    Case 56
      High = 1.8340080864093424
      Low = 3.283107224245627E-17
    Case 57
      High = 1.8539791250833855
      Low = 9.761887490727594E-17
    Case 58
      High = 1.8741676341103
      Low = -6.122763413004143E-17
    Case 59
      High = 1.8945759815869656
      Low = 3.4034035352165297E-17
    Case 60
      High = 1.9152065613971474
      Low = -1.0619946056195963E-16
    Case 61
      High = 1.9360617934922943
      Low = 1.0332385960676326E-16
    Case 62
      High = 1.9571441241754002
      Low = 8.960767791036668E-17
    Case Else
      High = 1.978456026387951
      Low = 4.0388753109278167E-17
  End Select
End Sub

'Works out Sin (Which 1), Cos (2) or Tan (3) of a number below 2^63 (checked by the caller). The angle is brought to
'-pi/4 to pi/4 and a quarter turn count (MathReduce), and the sine or cosine of what is left worked out with
'twice the digits (MathSine, MathCosine).
Private Function MathCircle(ByVal Number As Double, ByVal Which As Long) As Double
  Dim Size As Double
  Dim Quarter As Long
  Dim High As Double
  Dim Low As Double
  Dim SineHigh As Double
  Dim SineLow As Double
  Dim CosineHigh As Double
  Dim CosineLow As Double
  Dim Value As Double
  Dim Turn As Double

  If (Number < 0) Then Size = -Number Else Size = Number
  If (Size <= 0.78539816339744828) Then
    High = Size
  Else
    Call MathReduce(Size, Quarter, High, Low)
  End If
  If (Which = 2) Then
    Quarter = ((Quarter + 1) Mod 4)
  End If
  'Only what is used: Sin and Cos need the sine in even quarters, the cosine in odd ones; Tan both.
  If ((Which = 3) Or ((Quarter Mod 2) = 0)) Then Call MathSine(High, Low, SineHigh, SineLow)
  If ((Which = 3) Or ((Quarter Mod 2) = 1)) Then Call MathCosine(High, Low, CosineHigh, CosineLow)
  If (Which = 3) Then
    If ((Quarter Mod 2) = 0) Then
      Call MathDivide(SineHigh, SineLow, CosineHigh, CosineLow, Value, Turn)
    Else
      Call MathDivide(CosineHigh, CosineLow, SineHigh, SineLow, Value, Turn)
      Value = -Value
    End If
    If (Number < 0) Then Value = -Value
  Else
    Select Case Quarter
      Case 0
        Value = SineHigh
      Case 1
        Value = CosineHigh
      Case 2
        Value = -SineHigh
      Case Else
        Value = -CosineHigh
    End Select
    'The sine is odd: Sin(-x) = -Sin(x); the cosine is even (counted from the sine a quarter turn on).
    If ((Number < 0) And (Which = 1)) Then Value = -Value
  End If
  MathCircle = Value
End Function

'Brings an angle (Size, from pi/4 to below 2^63) to High + Low from -pi/4 to pi/4 and Quarter, the number of
'quarter turns taken away (0 to 3): Size times 2/pi is worked out exactly with 288 bits of 2/pi in limbs of 24
'bits (MathTwoOverPi), so even an angle very near a multiple of pi/2 keeps all its digits.
Private Sub MathReduce(ByVal Size As Double, ByRef Quarter As Long, ByRef High As Double, ByRef Low As Double)
  Dim Bits As LongLong
  Dim Mantissa As LongLong
  Dim Exponent As Long
  Dim MantissaHigh As LongLong
  Dim MantissaLow As LongLong
  Dim Limbs(0 To 15) As LongLong
  Dim Index As Long
  Dim Constant As LongLong
  Dim Carry As LongLong
  Dim Point As Long
  Dim Up As Boolean
  Dim Piece As LongLong
  Dim Span As Long
  Dim Value As Double
  Dim Sum As Double
  Dim Rest As Double
  Dim FractionHigh As Double
  Dim FractionLow As Double

  Bits = MathBits(Size)
  Mantissa = ((Bits And 4503599627370495) + 4503599627370496)
  Exponent = ((Bits \ 4503599627370496) - 1075)
  MantissaHigh = (Mantissa \ 16777216)
  MantissaLow = (Mantissa And 16777215)
  For Index = 1 To 12
    Constant = MathTwoOverPi(Index)
    Limbs(12 - Index) = (Limbs(12 - Index) + (MantissaLow * Constant))
    Limbs(13 - Index) = (Limbs(13 - Index) + (MantissaHigh * Constant))
  Next Index
  For Index = 0 To 14
    Carry = (Limbs(Index) \ 16777216)
    Limbs(Index) = (Limbs(Index) And 16777215)
    Limbs(Index + 1) = (Limbs(Index + 1) + Carry)
  Next Index
  'The bits from Point up are the whole quarter turns; the two lowest count, the one below rounds.
  Point = (288 - Exponent)
  Quarter = CLng((Limbs(Point \ 24) \ MathPowerWhole(Point Mod 24)) And 1)
  Quarter = (Quarter + (2 * CLng((Limbs((Point + 1) \ 24) \ MathPowerWhole((Point + 1) Mod 24)) And 1)))
  Up = (((Limbs((Point - 1) \ 24) \ MathPowerWhole((Point - 1) Mod 24)) And 1) = 1)
  'The fraction below Point (from 1, less the fraction, when rounded up), with twice the digits.
  For Index = ((Point - 1) \ 24) To 0 Step -1
    If (Index = ((Point - 1) \ 24)) Then Span = (Point - (24 * Index)) Else Span = 24
    Piece = (Limbs(Index) And (MathPowerWhole(Span) - 1))
    If Up Then Piece = ((MathPowerWhole(Span) - 1) - Piece)
    Value = (Piece * MathTwo((24 * Index) - Point))
    Call MathSum(FractionHigh, Value, Sum, Rest)
    FractionHigh = Sum
    FractionLow = (FractionLow + Rest)
  Next Index
  Sum = (FractionHigh + FractionLow)
  FractionLow = ((FractionHigh - Sum) + FractionLow)
  FractionHigh = Sum
  Call MathMultiply(FractionHigh, FractionLow, 1.5707963267948966, 6.123233995736766E-17, High, Low)
  If Up Then
    Quarter = ((Quarter + 1) Mod 4)
    High = -High
    Low = -Low
  End If
End Sub

'Works out the sine of High + Low (from -pi/4 to pi/4, Low much smaller) as High + Low: the series of sin to
'x^19, and the cosine's first terms for Low.
Private Sub MathSine(ByVal High As Double, ByVal Low As Double, ByRef SineHigh As Double, ByRef SineLow As Double)
  Dim Square As Double
  Dim Series As Double
  Dim Tail As Double

  Square = (High * High)
  Series = (-0.16666666666666666 + (Square * (0.0083333333333333332 + (Square * (-0.00019841269841269841 + (Square * (2.7557319223985893E-06 + _
    (Square * (-2.505210838544172E-08 + (Square * (1.6059043836821613E-10 + (Square * (-7.6471637318198164E-13 + _
    (Square * (2.8114572543455206E-15 + (Square * -8.2206352466243295E-18))))))))))))))))
  Tail = ((High * (Square * Series)) + (Low * (1 - (Square * 0.5))))
  SineHigh = (High + Tail)
  SineLow = ((High - SineHigh) + Tail)
End Sub

'Works out the cosine of High + Low (from -pi/4 to pi/4, Low much smaller) as High + Low: 1 - x^2/2 with x^2
'exact (MathProduct), the series of cos to x^20, and the sine's first term for Low.
Private Sub MathCosine(ByVal High As Double, ByVal Low As Double, ByRef CosineHigh As Double, ByRef CosineLow As Double)
  Dim SquareHigh As Double
  Dim SquareLow As Double
  Dim Half As Double
  Dim Whole As Double
  Dim Rest As Double
  Dim Series As Double
  Dim Tail As Double

  Call MathProduct(High, High, SquareHigh, SquareLow)
  Half = (SquareHigh * 0.5)
  Whole = (1 - Half)
  Rest = ((1 - Whole) - Half)
  Series = (0.041666666666666664 + (SquareHigh * (-0.0013888888888888889 + (SquareHigh * (2.4801587301587302E-05 + (SquareHigh * (-2.7557319223985888E-07 + _
    (SquareHigh * (2.08767569878681E-09 + (SquareHigh * (-1.1470745597729725E-11 + (SquareHigh * (4.7794773323873853E-14 + _
    (SquareHigh * (-1.5619206968586225E-16 + (SquareHigh * 4.1103176233121648E-19))))))))))))))))
  Tail = (Rest + ((((SquareHigh * SquareHigh) * Series) - (SquareLow * 0.5)) - (High * Low)))
  CosineHigh = (Whole + Tail)
  CosineLow = ((Whole - CosineHigh) + Tail)
End Sub

'Returns the series of atn(x) / x - 1 divided by x^2 for Square = x^2 (|x| below 0.44): -1/3 + x^2/5 - ...,
'to x^48.
Private Function MathAtnSeries(ByVal Square As Double) As Double
  Dim Series As Double

  Series = (-0.043478260869565216 + (Square * (0.040000000000000001 + (Square * (-0.037037037037037035 + (Square * (0.034482758620689655 + _
    (Square * (-0.032258064516129031 + (Square * (0.030303030303030304 + (Square * (-0.028571428571428571 + (Square * (0.027027027027027029 + _
    (Square * (-0.02564102564102564 + (Square * (0.024390243902439025 + (Square * (-0.023255813953488372 + (Square * (0.022222222222222223 + _
    (Square * (-0.021276595744680851 + (Square * 0.020408163265306121))))))))))))))))))))))))))
  MathAtnSeries = (-0.33333333333333331 + (Square * (0.20000000000000001 + (Square * (-0.14285714285714285 + (Square * (0.1111111111111111 + _
    (Square * (-0.090909090909090912 + (Square * (0.076923076923076927 + (Square * (-0.066666666666666666 + (Square * (0.058823529411764705 + _
    (Square * (-0.052631578947368418 + (Square * (0.047619047619047616 + (Square * Series))))))))))))))))))))
End Function

'Returns 24 bits of 2/pi: limb Index (1 is the first 24 bits after the point; 12 limbs, 288 bits).
Private Function MathTwoOverPi(ByVal Index As Long) As LongLong
  Select Case Index
    Case 1
      MathTwoOverPi = 10680707
    Case 2
      MathTwoOverPi = 7228996
    Case 3
      MathTwoOverPi = 1387004
    Case 4
      MathTwoOverPi = 2578385
    Case 5
      MathTwoOverPi = 16069853
    Case 6
      MathTwoOverPi = 12639074
    Case 7
      MathTwoOverPi = 9804092
    Case 8
      MathTwoOverPi = 4427841
    Case 9
      MathTwoOverPi = 16666979
    Case 10
      MathTwoOverPi = 11263675
    Case 11
      MathTwoOverPi = 12935607
    Case Else
      MathTwoOverPi = 2387514
  End Select
End Function

'Returns 2^Exponent as a whole number (Exponent 0 to 62): MathTwo's Double, which holds it exactly.
Private Function MathPowerWhole(ByVal Exponent As Long) As LongLong
  MathPowerWhole = MathTwo(Exponent)
End Function

'Returns 2^Exponent as a Double (Exponent from -1022 to 1023), made from its bits.
Private Function MathTwo(ByVal Exponent As Long) As Double
  MathTwo = MathFromBits((Exponent + 1023) * 4503599627370496)
End Function

'Returns the 64 bits of a Double.
Private Function MathBits(ByVal Number As Double) As LongLong
  MathBits = PeekLongLong(VarPtr(Number))
End Function

'Returns the Double whose 64 bits these are.
Private Function MathFromBits(ByVal Bits As LongLong) As Double
  Dim Number As Double

  PokeLongLong VarPtr(Number), Bits
  MathFromBits = Number
End Function

'Works out A + B exactly as High + Low (High the rounded sum, Low what rounding left out).
Private Sub MathSum(ByVal A As Double, ByVal B As Double, ByRef High As Double, ByRef Low As Double)
  Dim Back As Double

  High = (A + B)
  Back = (High - A)
  Low = ((A - (High - Back)) + (B - Back))
End Sub

'Works out A * B exactly as High + Low (Dekker: each split into two halves of 26 bits, whose products are
'exact). A and B stay far below 2^996.
Private Sub MathProduct(ByVal A As Double, ByVal B As Double, ByRef High As Double, ByRef Low As Double)
  Dim Big As Double
  Dim AHigh As Double
  Dim ALow As Double
  Dim BHigh As Double
  Dim BLow As Double

  Big = (134217729# * A)
  AHigh = (Big - (Big - A))
  ALow = (A - AHigh)
  Big = (134217729# * B)
  BHigh = (Big - (Big - B))
  BLow = (B - BHigh)
  High = (A * B)
  Low = ((((AHigh * BHigh) - High) + (AHigh * BLow)) + (ALow * BHigh)) + (ALow * BLow)
End Sub

'Adds two numbers of twice the digits (AHigh + ALow, BHigh + BLow) into High + Low.
Private Sub MathAddDouble(ByVal AHigh As Double, ByVal ALow As Double, ByVal BHigh As Double, ByVal BLow As Double, ByRef High As Double, ByRef Low As Double)
  Dim Sum As Double
  Dim Rest As Double

  Call MathSum(AHigh, BHigh, Sum, Rest)
  Rest = (Rest + (ALow + BLow))
  High = (Sum + Rest)
  Low = ((Sum - High) + Rest)
End Sub

'Multiplies two numbers of twice the digits (AHigh + ALow, BHigh + BLow) into High + Low.
Private Sub MathMultiply(ByVal AHigh As Double, ByVal ALow As Double, ByVal BHigh As Double, ByVal BLow As Double, ByRef High As Double, ByRef Low As Double)
  Dim Product As Double
  Dim Rest As Double

  Call MathProduct(AHigh, BHigh, Product, Rest)
  Rest = (Rest + ((AHigh * BLow) + (ALow * BHigh)))
  High = (Product + Rest)
  Low = ((Product - High) + Rest)
End Sub

'Multiplies a number of twice the digits (AHigh + ALow) by a Double into High + Low.
Private Sub MathTimes(ByVal AHigh As Double, ByVal ALow As Double, ByVal B As Double, ByRef High As Double, ByRef Low As Double)
  Dim Product As Double
  Dim Rest As Double

  Call MathProduct(AHigh, B, Product, Rest)
  Rest = (Rest + (ALow * B))
  High = (Product + Rest)
  Low = ((Product - High) + Rest)
End Sub

'Divides two numbers of twice the digits (AHigh + ALow by BHigh + BLow, not 0) into High + Low: the quotient,
'and the remainder (exact through MathProduct) divided once more.
Private Sub MathDivide(ByVal AHigh As Double, ByVal ALow As Double, ByVal BHigh As Double, ByVal BLow As Double, ByRef High As Double, ByRef Low As Double)
  Dim Quotient As Double
  Dim Product As Double
  Dim Rest As Double
  Dim Remainder As Double

  Quotient = (AHigh / BHigh)
  Call MathProduct(Quotient, BHigh, Product, Rest)
  Remainder = ((((AHigh - Product) - Rest) + ALow) - (Quotient * BLow))
  Rest = (Remainder / BHigh)
  High = (Quotient + Rest)
  Low = ((Quotient - High) + Rest)
End Sub
