Attribute VB_Name = "modFloat"
'Floating-point numbers written in a program (1.5, 1E-3, 2#, 0.1!): reads their text and works out the exact
'IEEE bits of the nearest Double or Single, rounded half to even, with whole numbers only (big numbers in
'16-bit limbs), so the compiler needs no floating-point arithmetic of its own.
Option Explicit

'A whole number of any size: Limbs(0) holds its lowest 16 bits; Count limbs are used (0 for zero).
Private Type BigNumber
  Limbs() As Long
  Count As Long
End Type

Private Const LIMB As Long = 65536
'Significant digits kept of a number written in a program (ReadFloatText).
Private Const MOST_DIGITS As Long = 800

'Tells whether the text of a floating-point number token makes a Single (it ends in !).
Public Function IsSingleText(ByVal Text As String) As Boolean
  IsSingleText = (Right$(Text, 1) = "!")
End Function

'Tells whether the text of a number token makes a Currency (it ends in @).
Public Function IsCurrencyText(ByVal Text As String) As Boolean
  IsCurrencyText = (Right$(Text, 1) = "@")
End Function

'Works out the value of a Currency number token's text (digits, an optional point and digits, an optional
'exponent E or D with a sign, then @) in 1/10000ths, as decimal digits: the digits are rounded half to even at
'the fourth place after the point (VB6, measured 2026-12-11: 1.00005@ is 1, 0.00015@ is 0.0002). Returns "" and
'sets Raw, or a message when the number is too large for a Currency (VB6: Syntax error).
Public Function CurrencyValue(ByVal Text As String, ByRef Raw As String) As String
  Dim Digits As String
  Dim Exponent As Long
  Dim Kept As Long
  Dim Dropped As String
  Dim Up As Boolean
  Dim Position As Long

  CurrencyValue = "The number " & Text & " is too large for a Currency (922337203685477.5807 at most)."
  If Not ReadFloatText(Text, Digits, Exponent) Then Exit Function
  'In 1/10000ths: the digits times 10 ^ (Exponent + 4).
  Exponent = (Exponent + 4)
  If (Len(Digits) = 0) Then
    Raw = "0"
  ElseIf (Exponent >= 0) Then
    If ((Len(Digits) + Exponent) > 19) Then Exit Function
    Raw = Digits & String$(Exponent, "0")
  Else
    Kept = (Len(Digits) + Exponent)
    If (Kept <= 0) Then
      Raw = "0"
    Else
      Raw = Left$(Digits, Kept)
    End If
    If (Kept >= 0) Then
      'Up when the digits dropped are more than half, or just half and the last digit kept is odd.
      Dropped = Mid$(Digits, (Kept + 1))
      If (Left$(Dropped, 1) > "5") Then
        Up = True
      ElseIf (Left$(Dropped, 1) = "5") Then
        For Position = 2 To Len(Dropped)
          If (Mid$(Dropped, Position, 1) <> "0") Then Up = True
        Next Position
        If ((InStr("13579", Right$(Raw, 1)) > 0)) Then Up = True
      End If
      If Up Then Raw = DigitsPlusOne(Raw)
    End If
  End If
  If Not DecimalAtMost(Raw, "9223372036854775807") Then Exit Function
  CurrencyValue = ""
End Function

'Rounds a number's text (digits, an optional point and digits, an optional exponent E with a sign; no sign of its
'own) times 10^Places half to even to a whole number, as a program reads text into a whole number (Places 0) or
'a Currency (Places 4; Strings.StringReadScaled), and sets Raw to its decimal digits. Returns False when it has more
'than 40 digits (far beyond 128 bits).
Public Function DecimalTextScaled(ByVal Text As String, ByVal Places As Long, ByRef Raw As String) As Boolean
  Dim Digits As String
  Dim Exponent As Long
  Dim Kept As Long
  Dim Dropped As String
  Dim Up As Boolean
  Dim Position As Long

  If Not ReadFloatText(Text, Digits, Exponent) Then Exit Function
  Exponent = (Exponent + Places)
  If (Len(Digits) = 0) Then
    Raw = "0"
  ElseIf (Exponent >= 0) Then
    If ((Len(Digits) + Exponent) > 40) Then Exit Function
    Raw = Digits & String$(Exponent, "0")
  Else
    Kept = (Len(Digits) + Exponent)
    If (Kept <= 0) Then
      Raw = "0"
    Else
      Raw = Left$(Digits, Kept)
    End If
    If (Kept >= 0) Then
      'Up when the digits dropped are more than half, or just half and the last digit kept is odd.
      Dropped = Mid$(Digits, (Kept + 1))
      If (Left$(Dropped, 1) > "5") Then
        Up = True
      ElseIf (Left$(Dropped, 1) = "5") Then
        For Position = 2 To Len(Dropped)
          If (Mid$(Dropped, Position, 1) <> "0") Then Up = True
        Next Position
        If ((InStr("13579", Right$(Raw, 1)) > 0)) Then Up = True
      End If
      If Up Then Raw = DigitsPlusOne(Raw)
    End If
  End If
  DecimalTextScaled = True
End Function

'Returns decimal digits (no sign) plus 1.
Private Function DigitsPlusOne(ByVal Digits As String) As String
  Dim Position As Long
  Dim Digit As Long

  Position = Len(Digits)
  Do While (Position > 0)
    Digit = (AscW(Mid$(Digits, Position, 1)) - 48)
    If (Digit < 9) Then
      DigitsPlusOne = Left$(Digits, (Position - 1)) & ChrW$(49 + Digit) & String$((Len(Digits) - Position), "0")
      Exit Function
    End If
    Position = (Position - 1)
  Loop
  DigitsPlusOne = "1" & String$(Len(Digits), "0")
End Function

'Works out the bits of a floating-point number token's text (digits, an optional point and digits, an optional
'exponent E or D with a sign, an optional ! or #) as LLVM writes a Double constant: 0x and 16 hex digits (a
'Single's value is written as the Double it is exactly). Returns "" and sets Bits, or a message when the
'number is too large for its type.
Public Function FloatBits(ByVal Text As String, ByRef Bits As String) As String
  Dim Digits As String
  Dim Exponent As Long
  Dim IsSingle As Boolean
  Dim Mantissa As BigNumber
  Dim Power As Long
  Dim Precision As Long
  Dim Lowest As Long
  Dim Highest As Long

  IsSingle = IsSingleText(Text)
  If Not ReadFloatText(Text, Digits, Exponent) Then
    If IsSingle Then
      FloatBits = "The number " & Text & " is too large for a Single (about 3.4E+38 at most)."
    Else
      FloatBits = "The number " & Text & " is too large for a Double (about 1.8E+308 at most)."
    End If
    Exit Function
  End If
  If IsSingle Then
    Precision = 24
    Lowest = -149
    Highest = 127
  Else
    Precision = 53
    Lowest = -1074
    Highest = 1023
  End If
  If (Len(Digits) = 0) Then
    Bits = "0x0000000000000000"
    Exit Function
  End If
  If Not NearestBinary(Digits, Exponent, Precision, Lowest, Mantissa, Power) Then
    Bits = "0x0000000000000000"
    Exit Function
  End If
  If ((BitLength(Mantissa) + Power - 1) > Highest) Then
    If IsSingle Then
      FloatBits = "The number " & Text & " is too large for a Single (about 3.4E+38 at most)."
    Else
      FloatBits = "The number " & Text & " is too large for a Double (about 1.8E+308 at most)."
    End If
    Exit Function
  End If
  Bits = DoubleHex(Mantissa, Power)
End Function

'Splits a floating-point number's text into its significant digits (no leading zeros; "" for zero) and the
'power of ten they are multiplied by. Returns False when the number is far too large for any type. Beyond
'MOST_DIGITS significant digits the rest only says whether it is more than the digits kept: a 1 after them
'stands for any that are not 0 (768 digits always decide how a Double rounds), so a number of a million
'digits takes no longer than one of 800.
Private Function ReadFloatText(ByVal Text As String, ByRef Digits As String, ByRef Exponent As Long) As Boolean
  Dim Position As Long
  Dim Char As String
  Dim InFraction As Boolean
  Dim ExponentText As String
  Dim Negative As Boolean
  Dim Dropped As Boolean

  Position = 1
  Do While (Position <= Len(Text))
    Char = Mid$(Text, Position, 1)
    If ((Char >= "0") And (Char <= "9")) Then
      If (Len(Digits) >= MOST_DIGITS) Then
        'Dropped: a whole-number digit still makes the number 10 times larger.
        If (Char <> "0") Then Dropped = True
        If Not InFraction Then Exponent = (Exponent + 1)
      Else
        If ((Len(Digits) > 0) Or (Char <> "0")) Then Digits = Digits & Char
        If InFraction Then Exponent = (Exponent - 1)
      End If
    ElseIf (Char = ".") Then
      InFraction = True
    Else
      Exit Do
    End If
    Position = (Position + 1)
  Loop
  If (Position <= Len(Text)) Then
    Char = Mid$(Text, Position, 1)
    If ((Char = "e") Or (Char = "E") Or (Char = "d") Or (Char = "D")) Then
      Position = (Position + 1)
      Char = Mid$(Text, Position, 1)
      If (Char = "-") Then
        Negative = True
        Position = (Position + 1)
      ElseIf (Char = "+") Then
        Position = (Position + 1)
      End If
      Do While (Position <= Len(Text))
        Char = Mid$(Text, Position, 1)
        If ((Char < "0") Or (Char > "9")) Then Exit Do
        If ((Len(ExponentText) > 0) Or (Char <> "0")) Then ExponentText = ExponentText & Char
        Position = (Position + 1)
      Loop
    End If
  End If
  ReadFloatText = True
  If (Len(Digits) = 0) Then Exit Function
  If Dropped Then
    Digits = Digits & "1"
    Exponent = (Exponent - 1)
  End If
  If (Len(ExponentText) > 6) Then
    'Far beyond any type: zero when negative, too large otherwise.
    If Negative Then Digits = "" Else ReadFloatText = False
    Exit Function
  End If
  If Negative Then Exponent = (Exponent - CLng("0" & ExponentText)) Else Exponent = (Exponent + CLng("0" & ExponentText))
  'Its size in powers of ten: beyond 1E+310 too large, below 1E-400 zero.
  If ((Len(Digits) + Exponent) > 310) Then
    ReadFloatText = False
  ElseIf ((Len(Digits) + Exponent) < -400) Then
    Digits = ""
  End If
End Function

'Works out the nearest number Mantissa * 2^Power to Digits * 10^Exponent with at most Precision bits, rounded half
'to even; Power is never below Lowest (smaller numbers lose bits, as IEEE's subnormal numbers do). Returns
'False when the number rounds to zero.
Private Function NearestBinary(ByVal Digits As String, ByVal Exponent As Long, ByVal Precision As Long, ByVal Lowest As Long, Mantissa As BigNumber, ByRef Power As Long) As Boolean
  Dim Top As BigNumber
  Dim Bottom As BigNumber
  Dim Scaled As BigNumber
  Dim Divisor As BigNumber
  Dim Rest As BigNumber
  Dim Index As Long
  Dim Comparison As Long

  BigFromDecimal Top, Digits
  BigSetSmall Bottom, 1
  For Index = 1 To Abs(Exponent)
    If (Exponent > 0) Then BigMultiplySmall Top, 10 Else BigMultiplySmall Bottom, 10
  Next Index
  'A first guess of the power of two that leaves Precision bits, then at most one step up.
  Power = (BitLength(Top) - BitLength(Bottom) - Precision)
  If (Power < Lowest) Then Power = Lowest
  Do
    BigCopy Scaled, Top
    BigCopy Divisor, Bottom
    If (Power > 0) Then BigShiftLeft Divisor, Power Else BigShiftLeft Scaled, -Power
    BigDivide Scaled, Divisor, Mantissa, Rest
    If (BitLength(Mantissa) <= Precision) Then Exit Do
    Power = (Power + 1)
  Loop
  'Round half to even: twice the rest against the divisor.
  BigShiftLeft Rest, 1
  Comparison = BigCompare(Rest, Divisor)
  If ((Comparison > 0) Or ((Comparison = 0) And IsOdd(Mantissa))) Then
    BigAddSmall Mantissa, 1
    If (BitLength(Mantissa) > Precision) Then
      BigShiftRightOne Mantissa
      Power = (Power + 1)
    End If
  End If
  NearestBinary = (Mantissa.Count > 0)
End Function

'Writes Mantissa * 2^Power (exact in a Double: at most 53 bits) as LLVM's Double constant, 0x and 16 hex digits.
Private Function DoubleHex(Mantissa As BigNumber, ByVal Power As Long) As String
  Dim Value As BigNumber
  Dim Field As Long
  Dim Parts(0 To 3) As Long
  Dim Index As Long
  Dim Text As String

  BigCopy Value, Mantissa
  Do While ((BitLength(Value) < 53) And (Power > -1074))
    BigShiftLeft Value, 1
    Power = (Power - 1)
  Loop
  If (BitLength(Value) = 53) Then Field = (Power + 1075) Else Field = 0
  For Index = 0 To 3
    If (Index < Value.Count) Then Parts(Index) = Value.Limbs(Index)
  Next Index
  'The top 16 bits: 11 of the exponent, then the mantissa's highest 4 (its bit 52, the implied 1, dropped).
  Parts(3) = ((Parts(3) And 15) Or (Field * 16))
  Text = "0x"
  For Index = 3 To 0 Step -1
    Text = Text & Right$("000" & Hex$(Parts(Index)), 4)
  Next Index
  DoubleHex = Text
End Function

'Works out A + B, A - B, A * B or A / B (Operation: "+", "-", "*" or "/") of two Singles or Doubles written as
'FloatBits writes them, exactly, then rounded half to even to a Single (IsSingle) or a Double, as the program's
'own arithmetic would (IEEE). Returns 0 and sets Result, or the error a program would get: 6 when the result is
'too large for its type (or 0 / 0), 11 for a division by zero.
Public Function FloatArithmetic(ByVal Operation As String, ByVal A As String, ByVal B As String, ByVal IsSingle As Boolean, ByRef Result As String) As Long
  Dim NegativeA As Boolean
  Dim NegativeB As Boolean
  Dim MantissaA As BigNumber
  Dim MantissaB As BigNumber
  Dim PowerA As Long
  Dim PowerB As Long
  Dim Mantissa As BigNumber
  Dim Rest As BigNumber
  Dim Power As Long
  Dim Negative As Boolean
  Dim Sticky As Boolean
  Dim Shift As Long

  UnpackFloat A, NegativeA, MantissaA, PowerA
  UnpackFloat B, NegativeB, MantissaB, PowerB
  Select Case Operation
    Case "+", "-"
      If (Operation = "-") Then NegativeB = Not NegativeB
      'Both at the lower power of two, so their sum is exact.
      If (PowerA > PowerB) Then
        BigShiftLeft MantissaA, (PowerA - PowerB)
        Power = PowerB
      Else
        BigShiftLeft MantissaB, (PowerB - PowerA)
        Power = PowerA
      End If
      If (NegativeA = NegativeB) Then
        BigCopy Mantissa, MantissaA
        BigAdd Mantissa, MantissaB
        Negative = NegativeA
      ElseIf (BigCompare(MantissaA, MantissaB) >= 0) Then
        BigCopy Mantissa, MantissaA
        BigSubtract Mantissa, MantissaB
        Negative = NegativeA
      Else
        BigCopy Mantissa, MantissaB
        BigSubtract Mantissa, MantissaA
        Negative = NegativeB
      End If
      'An exact 0 of two numbers of other signs is +0 (IEEE); -0 + -0 stays -0.
      If ((Mantissa.Count = 0) And (NegativeA <> NegativeB)) Then Negative = False
    Case "*"
      BigMultiply MantissaA, MantissaB, Mantissa
      Power = (PowerA + PowerB)
      Negative = (NegativeA <> NegativeB)
    Case Else
      Negative = (NegativeA <> NegativeB)
      If (MantissaB.Count = 0) Then
        If (MantissaA.Count = 0) Then FloatArithmetic = 6 Else FloatArithmetic = 11
        Exit Function
      End If
      'Enough bits for the quotient to have at least 56; what is left over only says it is not exact.
      Shift = (56 + BitLength(MantissaB) - BitLength(MantissaA))
      If (Shift < 0) Then Shift = 0
      BigShiftLeft MantissaA, Shift
      BigDivide MantissaA, MantissaB, Mantissa, Rest
      Sticky = (Rest.Count > 0)
      Power = (PowerA - PowerB - Shift)
  End Select
  If Not PackFloat(Negative, Mantissa, Power, Sticky, IsSingle, Result) Then FloatArithmetic = 6
End Function

'Works out A ^ B of two Doubles (as FloatBits writes them) as a program does when it runs: the same Double steps
'as the library's Power (std-lib\Math.bas: e^(B * log A) with twice the digits, MathLog and MathExp, rounded once
'by MathRound, an exact halfway check), each one rounded as IEEE rounds it (FloatArithmetic), so a constant has
'the very bits the program would work out.
'Returns 0 and sets Result, or the error a program would get: 5 for 0 to a negative power or a negative number
'to a power that is not whole, 6 when the result is too large for a Double.
Public Function FloatPowerAsProgram(ByVal A As String, ByVal B As String, ByRef Result As String) As Long
  Dim Size As String
  Dim Negative As Boolean
  Dim Half As String
  Dim LogHigh As String
  Dim LogLow As String
  Dim High As String
  Dim Low As String
  Dim Total As String
  Dim Overflow As Boolean
  Dim Shift As Long
  Dim Other As String
  Dim Unsure As Boolean
  Dim Text As String

  If FloatIsZero(B) Then
    Result = "0x3FF0000000000000"
    Exit Function
  End If
  If FloatIsZero(A) Then
    If (FloatCompare(B, FloatZero()) < 0) Then
      FloatPowerAsProgram = 5
      Exit Function
    End If
    Result = FloatZero()
    Exit Function
  End If
  Size = A
  If (FloatCompare(A, FloatZero()) < 0) Then
    If Not FloatIsWhole(B, Text) Then
      FloatPowerAsProgram = 5
      Exit Function
    End If
    Size = FloatNegate(A)
    'Odd whole powers keep the sign; from 2^53 up every Double is even.
    If ((FloatCompare(B, ProgramDouble("9007199254740992#")) < 0) And (FloatCompare(B, FloatNegate(ProgramDouble("9007199254740992#"))) > 0)) Then
      Half = DoubleStep("*", B, ProgramDouble("0.5"))
      Negative = Not FloatIsWhole(Half, Text)
    End If
  End If
  If (FloatCompare(Size, ProgramDouble("1")) = 0) Then
    If Negative Then Result = "0xBFF0000000000000" Else Result = "0x3FF0000000000000"
    Exit Function
  End If
  If Not ((FloatCompare(B, ProgramDouble("1E+19")) < 0) And (FloatCompare(B, FloatNegate(ProgramDouble("1E+19"))) > 0)) Then
    If ((FloatCompare(Size, ProgramDouble("1")) > 0) = (FloatCompare(B, FloatZero()) > 0)) Then
      FloatPowerAsProgram = 6
      Exit Function
    End If
    Result = FloatZero()
    Exit Function
  End If
  DoubleLog Size, LogHigh, LogLow
  DoubleProduct B, LogHigh, High, Low
  Low = DoubleStep("+", Low, DoubleStep("*", B, LogLow))
  Total = DoubleStep("+", High, Low)
  Low = DoubleStep("+", DoubleStep("-", High, Total), Low)
  High = Total
  If Not (FloatCompare(High, ProgramDouble("709.78271289338397")) <= 0) Then
    FloatPowerAsProgram = 6
    Exit Function
  End If
  If (FloatCompare(High, FloatNegate(ProgramDouble("745.2"))) < 0) Then
    Result = FloatZero()
    Exit Function
  End If
  DoubleExp High, Low, High, Low, Shift
  Total = DoubleRound(High, Low, Shift, Other, Unsure, Overflow)
  If Overflow Then
    FloatPowerAsProgram = 6
    Exit Function
  End If
  If Unsure Then
    If DoubleIsHalfway(Size, B, Total, Other) Then
      If ((HexDigitValue(Right$(Total, 1)) And 1) <> 0) Then Total = Other
    Else
      Total = WidePowerDecide(Size, B, Total, Other)
      If (Total = "0x7FF0000000000000") Then
        FloatPowerAsProgram = 6
        Exit Function
      End If
    End If
  End If
  If Negative Then Result = FloatNegate(Total) Else Result = Total
End Function

'Returns the bits of +0 as FloatBits writes them.
Private Function FloatZero() As String
  FloatZero = "0x0000000000000000"
End Function

'Returns the bits of a Double written in the library's source (as the compiler reads it there).
Private Function ProgramDouble(ByVal Text As String) As String
  Dim Bits As String

  Call FloatBits(Text, Bits)
  ProgramDouble = Bits
End Function

'Returns A + B, A - B, A * B or A / B of two Doubles, rounded as a program rounds it (FloatArithmetic). The
'steps of FloatPowerAsProgram stay far from overflow, as the library's do.
Private Function DoubleStep(ByVal Operation As String, ByVal A As String, ByVal B As String) As String
  Dim Result As String

  Call FloatArithmetic(Operation, A, B, False, Result)
  DoubleStep = Result
End Function

'Returns a whole number (a Long) as the bits of a Double.
Private Function DoubleOfLong(ByVal Number As Long) As String
  DoubleOfLong = FloatFromDecimal(CStr(Number), False)
End Function

'Returns the 11 bits of a Double's exponent (0 for 0 and the numbers below the normal ones).
Private Function DoubleField(ByVal Bits As String) As Long
  DoubleField = ((((HexDigitValue(Mid$(Bits, 3, 1)) * 256) + (HexDigitValue(Mid$(Bits, 4, 1)) * 16)) + HexDigitValue(Mid$(Bits, 5, 1))) And 2047)
End Function

'Returns 2^Exponent as a Double (Exponent from -1022 to 1023), as the library's MathTwo.
Private Function DoubleTwo(ByVal Exponent As Long) As String
  DoubleTwo = "0x" & Right$("00" & Hex$(Exponent + 1023), 3) & "0000000000000"
End Function

'Works out a series as the library writes it, from the inside out: Start, then for each coefficient in turn
'(written as in the library, separated by spaces) that coefficient + X * the value so far.
Private Function DoubleSeries(ByVal Coefficients As String, ByVal X As String, ByVal Start As String) As String
  Dim Position As Long
  Dim Gap As Long
  Dim Value As String

  Value = Start
  Position = 1
  Do While (Position <= Len(Coefficients))
    Gap = InStr(Position, Coefficients, " ")
    If (Gap = 0) Then Gap = (Len(Coefficients) + 1)
    Value = DoubleStep("+", ProgramDouble(Mid$(Coefficients, Position, (Gap - Position))), DoubleStep("*", X, Value))
    Position = (Gap + 1)
  Loop
  DoubleSeries = Value
End Function

'As the library's MathSum: A + B exactly as High + Low.
Private Sub DoubleSum(ByVal A As String, ByVal B As String, ByRef High As String, ByRef Low As String)
  Dim Back As String

  High = DoubleStep("+", A, B)
  Back = DoubleStep("-", High, A)
  Low = DoubleStep("+", DoubleStep("-", A, DoubleStep("-", High, Back)), DoubleStep("-", B, Back))
End Sub

'As the library's MathProduct: A * B exactly as High + Low (Dekker).
Private Sub DoubleProduct(ByVal A As String, ByVal B As String, ByRef High As String, ByRef Low As String)
  Dim Splitter As String
  Dim Big As String
  Dim AHigh As String
  Dim ALow As String
  Dim BHigh As String
  Dim BLow As String

  Splitter = ProgramDouble("134217729#")
  Big = DoubleStep("*", Splitter, A)
  AHigh = DoubleStep("-", Big, DoubleStep("-", Big, A))
  ALow = DoubleStep("-", A, AHigh)
  Big = DoubleStep("*", Splitter, B)
  BHigh = DoubleStep("-", Big, DoubleStep("-", Big, B))
  BLow = DoubleStep("-", B, BHigh)
  High = DoubleStep("*", A, B)
  Low = DoubleStep("-", DoubleStep("*", AHigh, BHigh), High)
  Low = DoubleStep("+", Low, DoubleStep("*", AHigh, BLow))
  Low = DoubleStep("+", Low, DoubleStep("*", ALow, BHigh))
  Low = DoubleStep("+", Low, DoubleStep("*", ALow, BLow))
End Sub

'As the library's MathAddDouble: (AHigh + ALow) + (BHigh + BLow) into High + Low.
Private Sub DoubleAddTwice(ByVal AHigh As String, ByVal ALow As String, ByVal BHigh As String, ByVal BLow As String, ByRef High As String, ByRef Low As String)
  Dim Sum As String
  Dim Rest As String

  DoubleSum AHigh, BHigh, Sum, Rest
  Rest = DoubleStep("+", Rest, DoubleStep("+", ALow, BLow))
  High = DoubleStep("+", Sum, Rest)
  Low = DoubleStep("+", DoubleStep("-", Sum, High), Rest)
End Sub

'As the library's MathMultiply: (AHigh + ALow) * (BHigh + BLow) into High + Low.
Private Sub DoubleMultiplyTwice(ByVal AHigh As String, ByVal ALow As String, ByVal BHigh As String, ByVal BLow As String, ByRef High As String, ByRef Low As String)
  Dim Product As String
  Dim Rest As String

  DoubleProduct AHigh, BHigh, Product, Rest
  Rest = DoubleStep("+", Rest, DoubleStep("+", DoubleStep("*", AHigh, BLow), DoubleStep("*", ALow, BHigh)))
  High = DoubleStep("+", Product, Rest)
  Low = DoubleStep("+", DoubleStep("-", Product, High), Rest)
End Sub

'As the library's MathDivide: (AHigh + ALow) / (BHigh + BLow) into High + Low.
Private Sub DoubleDivideTwice(ByVal AHigh As String, ByVal ALow As String, ByVal BHigh As String, ByVal BLow As String, ByRef High As String, ByRef Low As String)
  Dim Quotient As String
  Dim Product As String
  Dim Rest As String
  Dim Remainder As String

  Quotient = DoubleStep("/", AHigh, BHigh)
  DoubleProduct Quotient, BHigh, Product, Rest
  Remainder = DoubleStep("-", DoubleStep("-", AHigh, Product), Rest)
  Remainder = DoubleStep("-", DoubleStep("+", Remainder, ALow), DoubleStep("*", Quotient, BLow))
  Rest = DoubleStep("/", Remainder, BHigh)
  High = DoubleStep("+", Quotient, Rest)
  Low = DoubleStep("+", DoubleStep("-", Quotient, High), Rest)
End Sub

'Returns the bits of a Double written in the library's source with a minus sign or none (the library negates
'the literal, exactly).
Private Function SignedDouble(ByVal Text As String) As String
  If (Left$(Text, 1) = "-") Then
    SignedDouble = FloatNegate(ProgramDouble(Mid$(Text, 2)))
  Else
    SignedDouble = ProgramDouble(Text)
  End If
End Function

'Returns the bits of the Double next to A (above 0): above it for Delta 1, below it for -1, as the library's
'MathFromBits(MathBits(A) + Delta).
Private Function DoubleNext(ByVal A As String, ByVal Delta As Long) As String
  Dim Parts(0 To 3) As Long
  Dim Index As Long
  Dim Position As Long
  Dim Text As String

  For Index = 0 To 3
    For Position = 1 To 4
      Parts(Index) = ((Parts(Index) * 16) + HexDigitValue(Mid$(A, (2 + (Index * 4) + Position), 1)))
    Next Position
  Next Index
  Parts(3) = (Parts(3) + Delta)
  For Index = 3 To 1 Step -1
    If (Parts(Index) > 65535) Then
      Parts(Index) = (Parts(Index) - 65536)
      Parts(Index - 1) = (Parts(Index - 1) + 1)
    ElseIf (Parts(Index) < 0) Then
      Parts(Index) = (Parts(Index) + 65536)
      Parts(Index - 1) = (Parts(Index - 1) - 1)
    End If
  Next Index
  Text = "0x"
  For Index = 0 To 3
    Text = Text & Right$("000" & Hex$(Parts(Index)), 4)
  Next Index
  DoubleNext = Text
End Function

'Returns whether Gap is from -Bound to Bound.
Private Function DoubleWithin(ByVal Gap As String, ByVal Bound As String) As Boolean
  DoubleWithin = ((FloatCompare(Gap, Bound) <= 0) And (FloatCompare(Gap, FloatNegate(Bound)) >= 0))
End Function

'As the library's MathTimes: (AHigh + ALow) * B into High + Low.
Private Sub DoubleTimes(ByVal AHigh As String, ByVal ALow As String, ByVal B As String, ByRef High As String, ByRef Low As String)
  Dim Product As String
  Dim Rest As String

  DoubleProduct AHigh, B, Product, Rest
  Rest = DoubleStep("+", Rest, DoubleStep("*", ALow, B))
  High = DoubleStep("+", Product, Rest)
  Low = DoubleStep("+", DoubleStep("-", Product, High), Rest)
End Sub

'As the library's MathLog: the natural logarithm of a Double above 0 as High + Low.
Private Sub DoubleLog(ByVal Number As String, ByRef High As String, ByRef Low As String)
  Dim Field As Long
  Dim Exponent As Long
  Dim Scaled As String
  Dim Index As Long
  Dim Point As String
  Dim BottomHigh As String
  Dim BottomLow As String
  Dim SHigh As String
  Dim SLow As String
  Dim SquareHigh As String
  Dim SquareLow As String
  Dim Tail As String
  Dim SeriesHigh As String
  Dim SeriesLow As String
  Dim TableHigh As String
  Dim TableLow As String
  Dim Sum As String
  Dim Rest As String
  Dim Text As String

  Field = DoubleField(Number)
  If (Field = 0) Then
    Number = DoubleStep("*", Number, ProgramDouble("18014398509481984#"))
    Field = DoubleField(Number)
    Exponent = -54
  End If
  Exponent = (Exponent + (Field - 1023))
  'Its bits with the exponent of 1 (the mantissa from 1 to below 2).
  Scaled = "0x3FF" & Mid$(Number, 6)
  If (FloatCompare(Scaled, ProgramDouble("1.4142135623730951")) > 0) Then
    Scaled = DoubleStep("*", Scaled, ProgramDouble("0.5"))
    Exponent = (Exponent + 1)
  End If
  'Storing a Double in a Long rounds it half to even.
  Call FloatToDecimal(DoubleStep("*", Scaled, ProgramDouble("128")), Text)
  Index = CLng(Text)
  Point = DoubleStep("*", DoubleOfLong(Index), ProgramDouble("0.0078125"))
  DoubleSum Scaled, Point, BottomHigh, BottomLow
  DoubleDivideTwice DoubleStep("-", Scaled, Point), FloatZero(), BottomHigh, BottomLow, SHigh, SLow
  DoubleMultiplyTwice SHigh, SLow, SHigh, SLow, SquareHigh, SquareLow
  Tail = DoubleSeries("0.15384615384615385 0.18181818181818182 0.2222222222222222 0.2857142857142857", SquareHigh, _
    ProgramDouble("0.13333333333333333"))
  DoubleTimes SquareHigh, SquareLow, Tail, SeriesHigh, SeriesLow
  DoubleAddTwice ProgramDouble("0.4"), SignedDouble("-2.2204460492503132E-17"), SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleMultiplyTwice SquareHigh, SquareLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleAddTwice ProgramDouble("0.6666666666666666"), ProgramDouble("3.700743415417188E-17"), SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleMultiplyTwice SquareHigh, SquareLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleAddTwice ProgramDouble("2"), FloatZero(), SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleMultiplyTwice SHigh, SLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleLogTable Index, TableHigh, TableLow
  DoubleAddTwice TableHigh, TableLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleSum DoubleStep("*", DoubleOfLong(Exponent), ProgramDouble("0.6931471805582987")), _
    DoubleStep("*", DoubleOfLong(Exponent), ProgramDouble("1.6465949582866463E-12")), Sum, Rest
  Rest = DoubleStep("+", Rest, DoubleStep("*", DoubleOfLong(Exponent), ProgramDouble("3.061840736018652E-24")))
  DoubleAddTwice Sum, Rest, SeriesHigh, SeriesLow, High, Low
End Sub

'As the library's MathExp: e^(High + Low) (High from -745.2 to 709.79) as (ValueHigh + ValueLow) * 2^Shift.
Private Sub DoubleExp(ByVal High As String, ByVal Low As String, ByRef ValueHigh As String, ByRef ValueLow As String, ByRef Shift As Long)
  Dim Steps As Long
  Dim StepsBits As String
  Dim Index As Long
  Dim Part As String
  Dim Sum As String
  Dim Rest As String
  Dim RestHigh As String
  Dim RestLow As String
  Dim Tail As String
  Dim SeriesHigh As String
  Dim SeriesLow As String
  Dim TableHigh As String
  Dim TableLow As String
  Dim Text As String

  'Storing a Double in a Long rounds it half to even.
  Call FloatToDecimal(DoubleStep("*", High, ProgramDouble("92.33248261689366")), Text)
  Steps = CLng(Text)
  StepsBits = DoubleOfLong(Steps)
  Part = DoubleStep("-", High, DoubleStep("*", StepsBits, ProgramDouble("0.010830424695996044")))
  DoubleSum Part, FloatNegate(DoubleStep("*", StepsBits, ProgramDouble("2.5310172166025705E-13"))), Sum, Rest
  Rest = DoubleStep("+", Rest, DoubleStep("-", Low, DoubleStep("*", StepsBits, ProgramDouble("6.251695855647999E-24"))))
  RestHigh = DoubleStep("+", Sum, Rest)
  RestLow = DoubleStep("+", DoubleStep("-", Sum, RestHigh), Rest)
  Index = (Steps And 63)
  Shift = ((Steps - Index) \ 64)
  Tail = DoubleSeries("2.7557319223985893E-06 2.48015873015873E-05 0.0001984126984126984 0.001388888888888889", RestHigh, _
    ProgramDouble("2.755731922398589E-07"))
  DoubleAddTwice ProgramDouble("0.008333333333333333"), ProgramDouble("1.1564823173178714E-19"), DoubleStep("*", RestHigh, Tail), _
    FloatZero(), SeriesHigh, SeriesLow
  DoubleTimes SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow
  DoubleAddTwice ProgramDouble("0.041666666666666664"), ProgramDouble("2.3129646346357427E-18"), SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleTimes SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow
  DoubleAddTwice ProgramDouble("0.16666666666666666"), ProgramDouble("9.25185853854297E-18"), SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleTimes SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow
  DoubleAddTwice ProgramDouble("0.5"), FloatZero(), SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleTimes SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow
  DoubleAddTwice ProgramDouble("1"), FloatZero(), SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleTimes SeriesHigh, SeriesLow, RestHigh, SeriesHigh, SeriesLow
  DoubleAddTwice SeriesHigh, SeriesLow, DoubleStep("+", RestLow, DoubleStep("*", RestLow, SeriesHigh)), FloatZero(), SeriesHigh, SeriesLow
  DoubleExpTable Index, TableHigh, TableLow
  DoubleMultiplyTwice TableHigh, TableLow, SeriesHigh, SeriesLow, SeriesHigh, SeriesLow
  DoubleAddTwice TableHigh, TableLow, SeriesHigh, SeriesLow, ValueHigh, ValueLow
End Sub

'As the library's MathRound: (High + Low) * 2^Shift rounded once to a Double; Unsure and Other as there.
Private Function DoubleRound(ByVal High As String, ByVal Low As String, ByVal Shift As Long, ByRef Other As String, ByRef Unsure As Boolean, ByRef Overflow As Boolean) As String
  Dim Total As String
  Dim Power As Long
  Dim Half As String
  Dim Bound As String
  Dim Value As String
  Dim Big As String
  Dim Nearest As String
  Dim Rest As String
  Dim Step As String
  Dim HalfStep As String

  Total = DoubleStep("+", High, Low)
  Low = DoubleStep("+", DoubleStep("-", High, Total), Low)
  High = Total
  Power = ((DoubleField(High) - 1023) + Shift)
  If (Power >= 1024) Then
    Overflow = True
    Exit Function
  End If
  If (Power >= -1022) Then
    If (Shift >= 1024) Then
      Value = DoubleStep("*", DoubleStep("*", High, ProgramDouble("2")), DoubleTwo(Shift - 1))
    ElseIf (Shift <= -1022) Then
      Value = DoubleStep("*", DoubleStep("*", High, DoubleTwo(Shift + 54)), ProgramDouble("5.551115123125783E-17"))
    Else
      Value = DoubleStep("*", High, DoubleTwo(Shift))
    End If
    Bound = DoubleStep("*", High, ProgramDouble("3.2311742677852644E-27"))
    Half = DoubleStep("*", DoubleStep("-", DoubleNext(High, 1), High), ProgramDouble("0.5"))
    If DoubleWithin(DoubleStep("-", Low, Half), Bound) Then
      Unsure = True
      Other = DoubleNext(Value, 1)
    Else
      Half = DoubleStep("*", DoubleStep("-", High, DoubleNext(High, -1)), ProgramDouble("0.5"))
      If DoubleWithin(DoubleStep("+", Low, Half), Bound) Then
        Unsure = True
        Other = DoubleNext(Value, -1)
      End If
    End If
    DoubleRound = Value
    Exit Function
  End If
  Step = ProgramDouble("4.94065645841247E-324")
  HalfStep = ProgramDouble("4.450147717014403E-308")
  Big = DoubleStep("*", High, DoubleTwo(Shift + 54))
  Nearest = DoubleStep("*", Big, ProgramDouble("5.551115123125783E-17"))
  Rest = DoubleStep("-", Big, DoubleStep("*", Nearest, ProgramDouble("18014398509481984#")))
  Rest = DoubleStep("+", Rest, DoubleStep("*", Low, DoubleTwo(Shift + 54)))
  Bound = DoubleStep("*", Big, ProgramDouble("3.2311742677852644E-27"))
  Value = Nearest
  If (FloatCompare(Rest, HalfStep) > 0) Then
    Value = DoubleStep("+", Nearest, Step)
  ElseIf (FloatCompare(Rest, FloatNegate(HalfStep)) < 0) Then
    Value = DoubleStep("-", Nearest, Step)
  End If
  If DoubleWithin(DoubleStep("-", Rest, HalfStep), Bound) Then
    Unsure = True
    Other = DoubleStep("-", DoubleStep("+", Nearest, DoubleStep("+", Nearest, Step)), Value)
  ElseIf DoubleWithin(DoubleStep("+", Rest, HalfStep), Bound) Then
    Unsure = True
    Other = DoubleStep("-", DoubleStep("+", Nearest, DoubleStep("-", Nearest, Step)), Value)
  End If
  DoubleRound = Value
End Function

'As the library's MathIsHalfway: whether Size ^ Exponent (Size above 0) is exactly halfway between the Doubles A
'and B (neighbours, A above 0). The same test with big numbers: both are exact, so they always agree.
Private Function DoubleIsHalfway(ByVal Size As String, ByVal Exponent As String, ByVal A As String, ByVal B As String) As Boolean
  Dim Odd As BigNumber
  Dim Power As Long
  Dim OddB As BigNumber
  Dim PowerB As Long
  Dim Base As BigNumber
  Dim BasePower As Long
  Dim Top As BigNumber
  Dim TopPower As Long
  Dim TopCount As Long
  Dim Roots As Long
  Dim Root As BigNumber
  Dim Value As BigNumber
  Dim Product As BigNumber
  Dim Lowest As Long
  Dim Highest As Long
  Dim Candidate As Long
  Dim Found As Boolean
  Dim Index As Long
  Dim High As String
  Dim Low As String
  Dim Text As String

  If (FloatIsZero(A) Or FloatIsZero(B)) Then
    If FloatIsZero(A) Then OddPart B, Odd, Power Else OddPart A, Odd, Power
  Else
    OddPart A, Odd, Power
    OddPart B, OddB, PowerB
    If (Power > PowerB) Then
      BigShiftLeft Odd, (Power - PowerB)
      Power = PowerB
    ElseIf (PowerB > Power) Then
      BigShiftLeft OddB, (PowerB - Power)
    End If
    BigAdd Odd, OddB
  End If
  Power = (Power - 1)
  Do While Not IsOdd(Odd)
    BigShiftRightOne Odd
    Power = (Power + 1)
  Loop
  OddPart Size, Base, BasePower
  If (BitLength(Base) = 1) Then
    If (BitLength(Odd) <> 1) Then Exit Function
    DoubleProduct DoubleOfLong(BasePower), Exponent, High, Low
    DoubleIsHalfway = (FloatIsZero(Low) And (FloatCompare(High, DoubleOfLong(Power)) = 0))
    Exit Function
  End If
  If Not ((FloatCompare(Exponent, FloatZero()) > 0) And (FloatCompare(Exponent, ProgramDouble("40")) <= 0)) Then Exit Function
  OddPart Exponent, Top, TopPower
  If (TopPower < -6) Then Exit Function
  TopCount = CLng(BigToDecimal(Top))
  If (TopPower < 0) Then
    Roots = -TopPower
  Else
    TopCount = (TopCount * PowerOfTwo(TopPower))
  End If
  BigCopy Root, Base
  For Index = 1 To Roots
    'The whole square root, if Root (below 2^54) is a square: a search from 1 to 2^27.
    Lowest = 1
    Highest = 134217728
    Found = False
    Do While ((Lowest <= Highest) And Not Found)
      Candidate = ((Lowest + Highest) \ 2)
      BigFromDecimal Value, CStr(Candidate)
      BigMultiply Value, Value, Product
      Select Case BigCompare(Product, Root)
        Case 0
          BigCopy Root, Value
          Found = True
        Case -1
          Lowest = (Candidate + 1)
        Case Else
          Highest = (Candidate - 1)
      End Select
    Loop
    If Not Found Then Exit Function
  Next Index
  BigSetSmall Value, 1
  For Index = 1 To TopCount
    BigMultiply Value, Root, Product
    BigCopy Value, Product
    If (BitLength(Value) > 56) Then Exit Function
  Next Index
  If (BigCompare(Value, Odd) <> 0) Then Exit Function
  DoubleIsHalfway = ((BasePower * TopCount) = (Power * PowerOfTwo(Roots)))
End Function

'Sets Odd * 2^Power to a Double above 0, Odd odd.
Private Sub OddPart(ByVal A As String, Odd As BigNumber, ByRef Power As Long)
  Dim Negative As Boolean

  UnpackFloat A, Negative, Odd, Power
  Do While Not IsOdd(Odd)
    BigShiftRightOne Odd
    Power = (Power + 1)
  Loop
End Sub

'As the library's slow, exact check (std-lib\Math.bas, MathWideDecide and the MathWide... steps): a wide number is
'a whole number, the value times 2^336, and every step is the same exact whole-number step, rounded down where the
'library's drops bits, so both pick the same Double.

'As the library's MathPowerDecide: Value or Other (above 0), whichever is nearer to Size ^ Exponent.
Private Function WidePowerDecide(ByVal Size As String, ByVal Exponent As String, ByVal Value As String, ByVal Other As String) As String
  Dim Wide As BigNumber
  Dim Factor As BigNumber
  Dim Product As BigNumber
  Dim Negative As Boolean
  Dim Field As Long
  Dim Shift As Long
  Dim Scaling As Long
  Dim Below As Boolean

  WideLog Size, Wide, Negative
  Field = DoubleField(Exponent)
  If (Field = 0) Then Field = 1
  Shift = ((Field - 1022) - 28)
  If (Shift < 0) Then Shift = 0
  Below = (FloatCompare(Exponent, FloatZero()) < 0)
  If Below Then
    WideFromDouble FloatNegate(Exponent), -Shift, Factor
  Else
    WideFromDouble Exponent, -Shift, Factor
  End If
  WideMultiply Wide, Factor, Product
  BigShiftLeft Product, Shift
  WideExp Product, (Negative <> Below), Wide, Scaling
  WidePowerDecide = WideDecide(Wide, Scaling, Value, Other)
End Function

'As the library's MathWideDecide: Value or Other, whichever is nearer to Wide * 2^Scaling (Value when closer than
'2^-200 of it to halfway).
Private Function WideDecide(Wide As BigNumber, ByVal Scaling As Long, ByVal Value As String, ByVal Other As String) As String
  Dim Twice As BigNumber
  Dim Sum As BigNumber
  Dim Part As BigNumber
  Dim Margin As BigNumber
  Dim Rest As BigNumber
  Dim Larger As String
  Dim Smaller As String

  WideDecide = Value
  If (FloatCompare(Value, Other) > 0) Then
    Larger = Value
    Smaller = Other
  Else
    Larger = Other
    Smaller = Value
  End If
  BigCopy Twice, Wide
  BigAdd Twice, Wide
  WideFromDouble Value, -Scaling, Sum
  WideFromDouble Other, -Scaling, Part
  BigAdd Sum, Part
  BigSplit Wide, 199, Margin, Rest
  BigCopy Part, Sum
  BigAdd Part, Margin
  If (BigCompare(Twice, Part) > 0) Then
    WideDecide = Larger
    Exit Function
  End If
  BigCopy Part, Twice
  BigAdd Part, Margin
  If (BigCompare(Part, Sum) < 0) Then WideDecide = Smaller
End Function

'As the library's MathWideExp: e^Size (e^-Size when Negative) as Wide * 2^Scaling, Wide from 1 to 2.
Private Sub WideExp(Size As BigNumber, ByVal Negative As Boolean, Wide As BigNumber, ByRef Scaling As Long)
  Dim Two As BigNumber
  Dim Whole As BigNumber
  Dim Rest As BigNumber
  Dim Term As BigNumber
  Dim Product As BigNumber
  Dim Count As BigNumber
  Dim Steps As Long
  Dim Index As Long

  WideLn2 Two
  'Steps: the most whole times ln(2) that are at most Size (the library finds the same one from a guess).
  BigDivide Size, Two, Count, Rest
  Steps = CLng(BigToDecimal(Count))
  BigCopy Whole, Two
  BigMultiplySmall Whole, Steps
  If Negative Then
    If (BigCompare(Whole, Size) < 0) Then
      Steps = (Steps + 1)
      BigAdd Whole, Two
    End If
    BigCopy Rest, Whole
    BigSubtract Rest, Size
    Scaling = -Steps
  Else
    BigCopy Rest, Size
    BigSubtract Rest, Whole
    Scaling = Steps
  End If
  BigSplit Rest, 10, Product, Count
  BigCopy Rest, Product
  WideSet Wide, 1
  WideSet Term, 1
  For Index = 1 To 25
    WideMultiply Term, Rest, Product
    BigSetSmall Count, Index
    BigDivide Product, Count, Term, Whole
    BigAdd Wide, Term
  Next Index
  For Index = 1 To 10
    WideMultiply Wide, Wide, Product
    BigCopy Wide, Product
  Next Index
End Sub

'As the library's MathWideLog: the size of the natural logarithm of a Double above 0 (Negative when it is below 0).
Private Sub WideLog(ByVal Number As String, Wide As BigNumber, ByRef Negative As Boolean)
  Dim Field As Long
  Dim Exponent As Long
  Dim Scaled As String
  Dim High As String
  Dim Low As String
  Dim Below As Boolean
  Dim Part As BigNumber
  Dim Rise As BigNumber
  Dim Product As BigNumber
  Dim Rest As BigNumber
  Dim Scaling As Long
  Dim Pass As Long

  Field = DoubleField(Number)
  If (Field = 0) Then
    Number = DoubleStep("*", Number, ProgramDouble("18014398509481984#"))
    Field = DoubleField(Number)
    Exponent = -54
  End If
  Exponent = (Exponent + (Field - 1023))
  Scaled = "0x3FF" & Mid$(Number, 6)
  If (FloatCompare(Scaled, ProgramDouble("1.4142135623730951")) > 0) Then
    Scaled = DoubleStep("*", Scaled, ProgramDouble("0.5"))
    Exponent = (Exponent + 1)
  End If
  DoubleLog Scaled, High, Low
  WideSet Wide, 0
  If Not FloatIsZero(High) Then
    Below = (FloatCompare(High, FloatZero()) < 0)
    If Below Then
      High = FloatNegate(High)
      Low = FloatNegate(Low)
    End If
    WideFromDouble High, 0, Wide
    If (FloatCompare(Low, FloatZero()) < 0) Then
      WideFromDouble FloatNegate(Low), 0, Part
      BigSubtract Wide, Part
    Else
      WideFromDouble Low, 0, Part
      BigAdd Wide, Part
    End If
    For Pass = 1 To 2
      WideExp Wide, Not Below, Rise, Scaling
      WideFromDouble Scaled, 0, Part
      WideMultiply Part, Rise, Product
      If (Scaling < 0) Then
        BigSplit Product, -Scaling, Part, Rest
        BigCopy Product, Part
      ElseIf (Scaling > 0) Then
        BigShiftLeft Product, Scaling
      End If
      WideSet Part, 1
      If ((BigCompare(Product, Part) >= 0) <> Below) Then
        If Below Then
          BigSubtract Part, Product
          BigAdd Wide, Part
        Else
          BigSubtract Product, Part
          BigAdd Wide, Product
        End If
      Else
        If Below Then
          BigSubtract Product, Part
          BigSubtract Wide, Product
        Else
          BigSubtract Part, Product
          BigSubtract Wide, Part
        End If
      End If
    Next Pass
  End If
  Negative = Below
  If (Exponent = 0) Then Exit Sub
  WideLn2 Rise
  If (Exponent > 0) Then
    BigMultiplySmall Rise, Exponent
  Else
    BigMultiplySmall Rise, -Exponent
  End If
  If (Below = (Exponent < 0)) Then
    BigAdd Wide, Rise
  Else
    BigSubtract Rise, Wide
    BigCopy Wide, Rise
  End If
  Negative = (Exponent < 0)
End Sub

'Sets a wide number to ln(2) times 2^336, rounded down (the library's MathWideLn2).
Private Sub WideLn2(Wide As BigNumber)
  BigFromDecimal Wide, "97029547075906663113399169169657249852468808957681793420204833414125851958256514691306339555671037333"
End Sub

'Sets a wide number to a whole number (0 to 32767).
Private Sub WideSet(Wide As BigNumber, ByVal Whole As Long)
  BigSetSmall Wide, Whole
  BigShiftLeft Wide, 336
End Sub

'Sets a wide number to a Double (at least 0, as FloatBits writes it; the infinite Double counts as 2^1024) times
'2^Scaling, rounded down.
Private Sub WideFromDouble(ByVal Bits As String, ByVal Scaling As Long, Wide As BigNumber)
  Dim Negative As Boolean
  Dim Mantissa As BigNumber
  Dim Rest As BigNumber
  Dim Power As Long

  UnpackFloat Bits, Negative, Mantissa, Power
  Power = ((Power + Scaling) + 336)
  If (Power >= 0) Then
    BigCopy Wide, Mantissa
    BigShiftLeft Wide, Power
  Else
    BigSplit Mantissa, -Power, Wide, Rest
  End If
End Sub

'Sets Product to A * B of two wide numbers, rounded down.
Private Sub WideMultiply(A As BigNumber, B As BigNumber, Product As BigNumber)
  Dim Whole As BigNumber
  Dim Rest As BigNumber

  BigMultiply A, B, Whole
  BigSplit Whole, 336, Product, Rest
End Sub

'As the library's MathLogTable: log(Index / 128) with twice the digits (Index 90 to 181), the same literals.
Private Sub DoubleLogTable(ByVal Index As Long, ByRef High As String, ByRef Low As String)
  Dim Pair As String

  Select Case Index
    Case 90
      Pair = "-0.3522205935893521 -5.7233316949182485E-18"
    Case 91
      Pair = "-0.34117075740276714 1.9366790062602867E-17"
    Case 92
      Pair = "-0.33024168687057687 1.0828321637483858E-17"
    Case 93
      Pair = "-0.3194307707663612 -1.354256857264811E-18"
    Case 94
      Pair = "-0.3087354816496133 1.6199186085148102E-17"
    Case 95
      Pair = "-0.29815337231907635 1.720695867445866E-17"
    Case 96
      Pair = "-0.2876820724517809 -2.607160616442564E-17"
    Case 97
      Pair = "-0.27731928541623435 7.44528405583513E-18"
    Case 98
      Pair = "-0.26706278524904525 7.32891532732017E-18"
    Case 99
      Pair = "-0.2569104137850272 -2.502843296152504E-17"
    Case 100
      Pair = "-0.24686007793152578 -1.361743371748368E-17"
    Case 101
      Pair = "-0.2369097470783577 -1.9682402978398164E-18"
    Case 102
      Pair = "-0.22705745063534608 -9.551415762738488E-18"
    Case 103
      Pair = "-0.2173012756899814 -1.6168452453763015E-18"
    Case 104
      Pair = "-0.2076393647782445 -1.2053243216686129E-17"
    Case 105
      Pair = "-0.1980699137620938 -3.742843482461439E-18"
    Case 106
      Pair = "-0.18859116980755003 7.432164219196925E-18"
    Case 107
      Pair = "-0.179201429457711 1.0785017454858423E-17"
    Case 108
      Pair = "-0.16989903679539747 4.868008764439071E-19"
    Case 109
      Pair = "-0.16068238169047347 3.650183553047837E-18"
    Case 110
      Pair = "-0.15154989812720093 -5.1669593684615594E-18"
    Case 111
      Pair = "-0.14250006260728304 9.926388234225749E-18"
    Case 112
      Pair = "-0.13353139262452263 3.664457663660085E-18"
    Case 113
      Pair = "-0.1246424452072766 5.808912678940971E-18"
    Case 114
      Pair = "-0.1158318155251217 -4.338484369808096E-18"
    Case 115
      Pair = "-0.1070981355563671 1.73705104015906E-18"
    Case 116
      Pair = "-0.09844007281325252 4.439009633675136E-18"
    Case 117
      Pair = "-0.08985632912186105 6.273760163689594E-19"
    Case 118
      Pair = "-0.0813456394539524 -5.07707635593117E-18"
    Case 119
      Pair = "-0.07290677080808779 6.306860257532778E-18"
    Case 120
      Pair = "-0.06453852113757118 6.470486661692933E-18"
    Case 121
      Pair = "-0.05623971832287608 3.2835149805605613E-18"
    Case 122
      Pair = "-0.048009219186360606 -1.4390903347292205E-18"
    Case 123
      Pair = "-0.039845908547199674 3.129547680315208E-18"
    Case 124
      Pair = "-0.0317486983145803 -3.0382263084680858E-18"
    Case 125
      Pair = "-0.023716526617316044 1.5774243488668215E-18"
    Case 126
      Pair = "-0.015748356968139168 -1.0021578630528974E-18"
    Case 127
      Pair = "-0.007843177461025893 -2.764708154124904E-19"
    Case 128
      Pair = "0 0"
    Case 129
      Pair = "0.007782140442054949 -1.2819179123343845E-20"
    Case 130
      Pair = "0.015504186535965254 -3.278321022892429E-19"
    Case 131
      Pair = "0.02316705928153438 -1.1769544932063305E-18"
    Case 132
      Pair = "0.030771658666753687 1.0431732029005968E-18"
    Case 133
      Pair = "0.0383188643021366 -2.357996157351286E-18"
    Case 134
      Pair = "0.0458095360312942 1.902959866474257E-18"
    Case 135
      Pair = "0.053244514518812285 -1.665575816973663E-18"
    Case 136
      Pair = "0.06062462181643484 2.6424025938726934E-18"
    Case 137
      Pair = "0.06795066190850775 -1.2802141240611733E-18"
    Case 138
      Pair = "0.07522342123758753 -5.930604196293241E-18"
    Case 139
      Pair = "0.08244366921107459 5.700437773813987E-18"
    Case 140
      Pair = "0.08961215868968714 -5.4268129336647135E-18"
    Case 141
      Pair = "0.09672962645855111 -5.597397486289965E-19"
    Case 142
      Pair = "0.10379679368164356 5.47772415726659E-18"
    Case 143
      Pair = "0.11081436634029011 1.183748342825649E-18"
    Case 144
      Pair = "0.11778303565638346 -1.1971685747593677E-18"
    Case 145
      Pair = "0.12470347850095724 -4.6522609636496624E-18"
    Case 146
      Pair = "0.13157635778871926 1.1123000879729588E-17"
    Case 147
      Pair = "0.13840232285911913 4.447777301357527E-18"
    Case 148
      Pair = "0.1451820098444979 8.242418783022475E-18"
    Case 149
      Pair = "0.15191604202584197 6.4838631244022194E-18"
    Case 150
      Pair = "0.15860503017663857 1.1257003872182592E-17"
    Case 151
      Pair = "0.16524957289530717 -1.0094935622322628E-17"
    Case 152
      Pair = "0.17185025692665923 -6.0224538210113705E-18"
    Case 153
      Pair = "0.1784076574728183 -1.2432553788701131E-17"
    Case 154
      Pair = "0.184922338494012 3.0236614153574064E-18"
    Case 155
      Pair = "0.19139485299962947 -1.2129496905792884E-17"
    Case 156
      Pair = "0.19782574332991987 1.2821194372980142E-17"
    Case 157
      Pair = "0.2042155414286909 2.7338281018722773E-18"
    Case 158
      Pair = "0.21056476910734964 -4.249405314729895E-18"
    Case 159
      Pair = "0.21687393830061436 4.551026193234283E-18"
    Case 160
      Pair = "0.22314355131420976 -9.091270597324799E-18"
    Case 161
      Pair = "0.22937410106484582 9.927671823978025E-18"
    Case 162
      Pair = "0.2355660713127669 -2.3943371495187355E-18"
    Case 163
      Pair = "0.24171993688714516 8.900990022166643E-18"
    Case 164
      Pair = "0.24783616390458127 -1.2432209578702523E-17"
    Case 165
      Pair = "0.25391520998096345 -8.048097394424201E-18"
    Case 166
      Pair = "0.25995752443692605 2.069806938978935E-17"
    Case 167
      Pair = "0.26596354849713794 5.3393802761314314E-18"
    Case 168
      Pair = "0.27193371548364176 7.83319637697442E-19"
    Case 169
      Pair = "0.2778684510034563 -9.16018294909263E-19"
    Case 170
      Pair = "0.2837681731306446 -2.032665581126656E-17"
    Case 171
      Pair = "0.28963329258304266 2.0535953219858174E-17"
    Case 172
      Pair = "0.2954642128938359 -2.16461086040599E-17"
    Case 173
      Pair = "0.3012613305781618 -9.048511144048564E-18"
    Case 174
      Pair = "0.3070250352949119 -1.2319916200101964E-17"
    Case 175
      Pair = "0.3127557100038969 -1.451808353098951E-17"
    Case 176
      Pair = "0.3184537311185346 2.7114779367326236E-17"
    Case 177
      Pair = "0.324119468654212 -7.958214381893813E-18"
    Case 178
      Pair = "0.329753286372468 2.122020616196946E-18"
    Case 179
      Pair = "0.3353555419211378 1.834564437059473E-17"
    Case 180
      Pair = "0.3409265869705932 1.7467136443544747E-17"
    Case Else
      Pair = "0.34646676734620857 1.028583585496265E-17"
  End Select
  High = SignedDouble(Left$(Pair, (InStr(Pair, " ") - 1)))
  Low = SignedDouble(Mid$(Pair, (InStr(Pair, " ") + 1)))
End Sub

'As the library's MathExpTable: 2^(Index / 64) with twice the digits (Index 0 to 63), the same literals.
Private Sub DoubleExpTable(ByVal Index As Long, ByRef High As String, ByRef Low As String)
  Dim Pair As String

  Select Case Index
    Case 0
      Pair = "1 0"
    Case 1
      Pair = "1.0108892860517005 -1.5234778603368577E-17"
    Case 2
      Pair = "1.0218971486541166 5.109225028973444E-17"
    Case 3
      Pair = "1.0330248790212284 7.600838874027088E-18"
    Case 4
      Pair = "1.0442737824274138 8.551889705537965E-17"
    Case 5
      Pair = "1.0556451783605572 1.759325738772092E-18"
    Case 6
      Pair = "1.0671404006768237 -7.899853966841582E-17"
    Case 7
      Pair = "1.0787607977571199 -6.656660436056593E-17"
    Case 8
      Pair = "1.0905077326652577 -3.046782079812471E-17"
    Case 9
      Pair = "1.102382583307841 5.2660368715706944E-17"
    Case 10
      Pair = "1.1143867425958924 1.0410278456845571E-16"
    Case 11
      Pair = "1.1265216186082418 5.165856758795457E-17"
    Case 12
      Pair = "1.1387886347566916 8.912812676025408E-17"
    Case 13
      Pair = "1.1511892299529827 3.250710218863827E-17"
    Case 14
      Pair = "1.1637248587775775 3.8292048369240935E-17"
    Case 15
      Pair = "1.1763969916502812 5.554203254218079E-17"
    Case 16
      Pair = "1.189207115002721 3.982015231465646E-17"
    Case 17
      Pair = "1.202156731452703 6.644981499252301E-17"
    Case 18
      Pair = "1.215247359980469 -7.712630692681488E-17"
    Case 19
      Pair = "1.22848053610687 -1.89878163130253E-17"
    Case 20
      Pair = "1.241857812073484 4.658027591836937E-17"
    Case 21
      Pair = "1.255380757024691 -6.7113898212968784E-18"
    Case 22
      Pair = "1.2690509571917332 2.667932131342186E-18"
    Case 23
      Pair = "1.2828700160787783 1.713594918243561E-17"
    Case 24
      Pair = "1.2968395546510096 2.5382502794888315E-17"
    Case 25
      Pair = "1.3109612115247644 -7.181536135519454E-17"
    Case 26
      Pair = "1.3252366431597413 -2.8587312100388614E-17"
    Case 27
      Pair = "1.339667524053303 8.927282594831732E-17"
    Case 28
      Pair = "1.3542555469368927 7.70094837980299E-17"
    Case 29
      Pair = "1.3690024229745905 9.593797919118849E-17"
    Case 30
      Pair = "1.383909881963832 -6.770511658794786E-17"
    Case 31
      Pair = "1.3989796725383112 -9.614213209051323E-17"
    Case 32
      Pair = "1.4142135623730951 -9.667293313452913E-17"
    Case 33
      Pair = "1.42961333839197 -1.2031642489053655E-17"
    Case 34
      Pair = "1.4451808069770467 -3.0237581349939873E-17"
    Case 35
      Pair = "1.460917794180647 -5.600377186075216E-17"
    Case 36
      Pair = "1.4768261459394993 -3.483994556892796E-17"
    Case 37
      Pair = "1.4929077282912648 1.4192920154284036E-17"
    Case 38
      Pair = "1.5091644275934228 -1.016455327754295E-16"
    Case 39
      Pair = "1.5255981507445384 -1.1024941712342561E-16"
    Case 40
      Pair = "1.5422108254079407 7.949834809697621E-17"
    Case 41
      Pair = "1.559004400237837 3.7812070533575275E-17"
    Case 42
      Pair = "1.5759808451078865 -1.0136916471278304E-17"
    Case 43
      Pair = "1.593142151342267 -1.0094406542311964E-16"
    Case 44
      Pair = "1.6104903319492543 2.4707192569797888E-17"
    Case 45
      Pair = "1.6280274218573478 -6.712955084707084E-17"
    Case 46
      Pair = "1.645755478153965 -1.0125679913674773E-16"
    Case 47
      Pair = "1.6636765803267364 5.8909926967131E-17"
    Case 48
      Pair = "1.681792830507429 8.199010020581497E-17"
    Case 49
      Pair = "1.7001063537185235 -8.0237193703977E-18"
    Case 50
      Pair = "1.718619298122478 -1.851380418263111E-17"
    Case 51
      Pair = "1.7373338352737062 3.164389299292957E-17"
    Case 52
      Pair = "1.7562521603732995 2.960140695448873E-17"
    Case 53
      Pair = "1.7753764925265212 6.429731796556572E-17"
    Case 54
      Pair = "1.7947090750031072 1.8227458427912087E-17"
    Case 55
      Pair = "1.8142521755003989 -9.969531538920349E-17"
    Case 56
      Pair = "1.8340080864093424 3.283107224245627E-17"
    Case 57
      Pair = "1.8539791250833855 9.761887490727594E-17"
    Case 58
      Pair = "1.8741676341103 -6.122763413004143E-17"
    Case 59
      Pair = "1.8945759815869656 3.4034035352165297E-17"
    Case 60
      Pair = "1.9152065613971474 -1.0619946056195963E-16"
    Case 61
      Pair = "1.9360617934922943 1.0332385960676326E-16"
    Case 62
      Pair = "1.9571441241754002 8.960767791036668E-17"
    Case Else
      Pair = "1.978456026387951 4.0388753109278167E-17"
  End Select
  High = SignedDouble(Left$(Pair, (InStr(Pair, " ") - 1)))
  Low = SignedDouble(Mid$(Pair, (InStr(Pair, " ") + 1)))
End Sub

'Returns -1, 0 or 1 as A is below, equal to or above B (Singles or Doubles as FloatBits writes them; -0 is 0).
Public Function FloatCompare(ByVal A As String, ByVal B As String) As Long
  Dim NegativeA As Boolean
  Dim NegativeB As Boolean
  Dim MantissaA As BigNumber
  Dim MantissaB As BigNumber
  Dim PowerA As Long
  Dim PowerB As Long

  UnpackFloat A, NegativeA, MantissaA, PowerA
  UnpackFloat B, NegativeB, MantissaB, PowerB
  If (MantissaA.Count = 0) Then NegativeA = False
  If (MantissaB.Count = 0) Then NegativeB = False
  If (NegativeA <> NegativeB) Then
    If NegativeA Then FloatCompare = -1 Else FloatCompare = 1
    Exit Function
  End If
  If (MantissaA.Count = 0) Or (MantissaB.Count = 0) Then
    'One is 0 (both of the same sign, so the other is not below it when it is positive).
    FloatCompare = BigCompare(MantissaA, MantissaB)
  ElseIf (PowerA > PowerB) Then
    BigShiftLeft MantissaA, (PowerA - PowerB)
    FloatCompare = BigCompare(MantissaA, MantissaB)
  Else
    BigShiftLeft MantissaB, (PowerB - PowerA)
    FloatCompare = BigCompare(MantissaA, MantissaB)
  End If
  If NegativeA Then FloatCompare = -FloatCompare
End Function

'Returns -A of a Single or Double as FloatBits writes it (its sign bit turned over, so -0 too, as a program does).
Public Function FloatNegate(ByVal A As String) As String
  Dim Top As Long

  Top = HexDigitValue(Mid$(A, 3, 1))
  If (Top >= 8) Then Top = (Top - 8) Else Top = (Top + 8)
  FloatNegate = "0x" & Hex$(Top) & Mid$(A, 4)
End Function

'Tells whether a Single or Double is 0 (or -0).
Public Function FloatIsZero(ByVal A As String) As Boolean
  FloatIsZero = ((Mid$(A, 4) = "000000000000000") And ((Mid$(A, 3, 1) = "0") Or (Mid$(A, 3, 1) = "8")))
End Function

'Rounds a Double (as FloatBits writes it) half to even to a Single, written the same way. Returns False when
'it is too large for a Single.
Public Function FloatToSingle(ByVal A As String, ByRef Result As String) As Boolean
  Dim Negative As Boolean
  Dim Mantissa As BigNumber
  Dim Power As Long

  UnpackFloat A, Negative, Mantissa, Power
  FloatToSingle = PackFloat(Negative, Mantissa, Power, False, True, Result)
End Function

'Works out the nearest Single (IsSingle) or Double to a whole number given as decimal text ("-" in front or
'not), written as FloatBits writes it. A whole number of up to 128 bits always fits.
Public Function FloatFromDecimal(ByVal Text As String, ByVal IsSingle As Boolean) As String
  Dim Negative As Boolean
  Dim Mantissa As BigNumber

  If (Left$(Text, 1) = "-") Then
    Negative = True
    Text = Mid$(Text, 2)
  End If
  BigFromDecimal Mantissa, Text
  Call PackFloat(Negative, Mantissa, 0, False, IsSingle, FloatFromDecimal)
End Function

'Rounds a Single or Double (as FloatBits writes it) half to even to a whole number, as a program does (2.5 is
'2, 3.5 is 4), and sets Text to it as decimal text ("-" in front when it is below 0). Returns False when it has
'more than 64 bits (it is far outside a LongLong).
Public Function FloatToDecimal(ByVal A As String, ByRef Text As String) As Boolean
  FloatToDecimal = FloatScaledToDecimal(A, 1, Text)
End Function

'Writes a Single or Double (as FloatBits writes it) as CStr does in a program (Strings.StringFromFloat): its
'exact value rounded halves away from zero to Precision significant digits (15 for a Double, 7 for a Single),
'without zeros at the end; with an exponent (1E+15, 1.5E-07) from 10^Precision up, and below 1 when the digits
'would reach past Precision places after the point. Zero (also -0) is "0".
Public Function FloatToText(ByVal A As String, ByVal Precision As Long) As String
  Dim Negative As Boolean
  Dim Mantissa As BigNumber
  Dim Power As Long
  Dim Digits As String
  Dim Exponent As Long
  Dim Index As Long
  Dim Used As Long
  Dim Text As String
  Dim ExponentText As String

  UnpackFloat A, Negative, Mantissa, Power
  If (Mantissa.Count = 0) Then
    FloatToText = "0"
    Exit Function
  End If
  'The exact value as Digits times 10^(Exponent - Len(Digits) + 1): Mantissa * 2^Power is Mantissa * 5^-Power
  'divided by 10^-Power when Power is below 0.
  If (Power >= 0) Then
    BigShiftLeft Mantissa, Power
    Digits = BigToDecimal(Mantissa)
    Exponent = (Len(Digits) - 1)
  Else
    For Index = 1 To -Power
      BigMultiplySmall Mantissa, 5
    Next Index
    Digits = BigToDecimal(Mantissa)
    Exponent = ((Len(Digits) - 1) + Power)
  End If
  If (Len(Digits) > Precision) Then
    If (AscW(Mid$(Digits, (Precision + 1), 1)) >= 53) Then
      Digits = DigitsPlusOne(Left$(Digits, Precision))
      If (Len(Digits) > Precision) Then
        Digits = Left$(Digits, Precision)
        Exponent = (Exponent + 1)
      End If
    Else
      Digits = Left$(Digits, Precision)
    End If
  End If
  Used = Len(Digits)
  Do While ((Used > 1) And (Mid$(Digits, Used, 1) = "0"))
    Used = (Used - 1)
  Loop
  Digits = Left$(Digits, Used)
  If ((Exponent >= Precision) Or ((Exponent < 0) And (((-Exponent - 1) + Used) > Precision))) Then
    Text = Left$(Digits, 1)
    If (Used > 1) Then Text = Text & "." & Mid$(Digits, 2)
    If (Exponent < 0) Then
      Text = Text & "E-"
      Exponent = -Exponent
    Else
      Text = Text & "E+"
    End If
    ExponentText = CStr(Exponent)
    If (Len(ExponentText) < 2) Then ExponentText = "0" & ExponentText
    Text = Text & ExponentText
  ElseIf (Exponent >= 0) Then
    If (Used > (Exponent + 1)) Then
      Text = Left$(Digits, (Exponent + 1)) & "." & Mid$(Digits, (Exponent + 2))
    Else
      Text = Digits & String$(((Exponent + 1) - Used), "0")
    End If
  Else
    Text = "0." & String$((-Exponent - 1), "0") & Digits
  End If
  If Negative Then Text = "-" & Text
  FloatToText = Text
End Function

'Cuts a Single or Double (as FloatBits writes it) to a whole number toward zero (2.9 is 2, -2.9 is -2), and sets
'Text to it as decimal text ("-" in front when it is below 0). Returns False when it has more than 64 bits.
Public Function FloatTruncatedToDecimal(ByVal A As String, ByRef Text As String) As Boolean
  Dim Negative As Boolean
  Dim Mantissa As BigNumber
  Dim Power As Long
  Dim Quotient As BigNumber
  Dim Rest As BigNumber

  UnpackFloat A, Negative, Mantissa, Power
  If (Power >= 0) Then
    If ((BitLength(Mantissa) + Power) > 64) Then Exit Function
    BigShiftLeft Mantissa, Power
  Else
    BigSplit Mantissa, -Power, Quotient, Rest
    BigCopy Mantissa, Quotient
  End If
  Text = BigToDecimal(Mantissa)
  If (Negative And (Text <> "0")) Then Text = "-" & Text
  FloatTruncatedToDecimal = True
End Function

'Rounds a Single or Double (as FloatBits writes it) to a Currency as a program does: its exact value in
'1/10000ths, rounded half to even (VB6: 0.00015 is 0.0001, that Double being just below the half), and sets Text
'to that whole number as decimal text. Returns False when it has more than 64 bits (far outside a Currency).
Public Function FloatToCurrency(ByVal A As String, ByRef Text As String) As Boolean
  FloatToCurrency = FloatScaledToDecimal(A, 10000, Text)
End Function

'Rounds a Single or Double (as FloatBits writes it) to a Currency for a comparison with one, as a program compares them
'(VB6, measured 2026-12-24, scratchpad t301\fix2\vb6\q1a and q2: 0@ = 0.00001 is True, and 1E20 > C is True with no
'error): its 1/10000ths rounded half to even (FloatToCurrency), as decimal text; beyond the Currency's range the number
'just beyond it on its side, so that it is larger or smaller than every Currency.
Public Function FloatCurrencyOrderText(ByVal A As String) As String
  Dim Text As String
  Dim Beyond As Boolean

  If FloatToCurrency(A, Text) Then
    Beyond = IsBeyondCurrency(Text)
  Else
    Beyond = True
  End If
  If Beyond Then
    If (HexDigitValue(Mid$(A, 3, 1)) >= 8) Then Text = "-9223372036854775809" Else Text = "9223372036854775808"
  End If
  FloatCurrencyOrderText = Text
End Function

'Tells whether a whole number of 1/10000ths (decimal text, no leading zeros) is beyond a Currency's range.
Private Function IsBeyondCurrency(ByVal Text As String) As Boolean
  Dim Limit As String

  If (Left$(Text, 1) = "-") Then
    Text = Mid$(Text, 2)
    Limit = "9223372036854775808"
  Else
    Limit = "9223372036854775807"
  End If
  If (Len(Text) <> Len(Limit)) Then
    IsBeyondCurrency = (Len(Text) > Len(Limit))
  Else
    IsBeyondCurrency = (Text > Limit)
  End If
End Function

'Rounds a Single or Double (as FloatBits writes it) times Factor half to even to a whole number, and sets Text to
'it as decimal text. Returns False when it has more than 64 bits.
Private Function FloatScaledToDecimal(ByVal A As String, ByVal Factor As Long, ByRef Text As String) As Boolean
  Dim Negative As Boolean
  Dim Mantissa As BigNumber
  Dim Power As Long
  Dim Divisor As BigNumber
  Dim Quotient As BigNumber
  Dim Rest As BigNumber
  Dim Comparison As Long

  UnpackFloat A, Negative, Mantissa, Power
  If (Factor <> 1) Then BigMultiplySmall Mantissa, Factor
  If (Power >= 0) Then
    If ((BitLength(Mantissa) + Power) > 64) Then Exit Function
    BigShiftLeft Mantissa, Power
  Else
    BigSetSmall Divisor, 1
    BigShiftLeft Divisor, -Power
    BigSplit Mantissa, -Power, Quotient, Rest
    BigShiftLeft Rest, 1
    Comparison = BigCompare(Rest, Divisor)
    If ((Comparison > 0) Or ((Comparison = 0) And IsOdd(Quotient))) Then BigAddSmall Quotient, 1
    BigCopy Mantissa, Quotient
  End If
  Text = BigToDecimal(Mantissa)
  If (Negative And (Text <> "0")) Then Text = "-" & Text
  FloatScaledToDecimal = True
End Function

'Tells whether a Single or Double (as FloatBits writes it) is a whole number, and sets Text to it as decimal text
'when it is one of at most 64 bits.
Private Function FloatIsWhole(ByVal A As String, ByRef Text As String) As Boolean
  Dim Negative As Boolean
  Dim Mantissa As BigNumber
  Dim Power As Long
  Dim Quotient As BigNumber
  Dim Rest As BigNumber

  UnpackFloat A, Negative, Mantissa, Power
  If (Power < 0) Then
    BigSplit Mantissa, -Power, Quotient, Rest
    If (Rest.Count > 0) Then Exit Function
  End If
  If Not FloatToDecimal(A, Text) Then Text = "99999999"
  FloatIsWhole = True
End Function

'Splits a Single or Double written as FloatBits writes it (0x and 16 hex digits of a Double) into its sign and
'Mantissa * 2^Power (Mantissa 0 for zero).
Private Sub UnpackFloat(ByVal Bits As String, ByRef Negative As Boolean, Mantissa As BigNumber, ByRef Power As Long)
  Dim Parts(0 To 3) As Long
  Dim Index As Long
  Dim Position As Long
  Dim Field As Long

  For Index = 0 To 3
    For Position = 1 To 4
      Parts(3 - Index) = ((Parts(3 - Index) * 16) + HexDigitValue(Mid$(Bits, (2 + (Index * 4) + Position), 1)))
    Next Position
  Next Index
  Negative = (Parts(3) >= 32768)
  Field = ((Parts(3) \ 16) And 2047)
  Parts(3) = (Parts(3) And 15)
  If (Field > 0) Then
    Parts(3) = (Parts(3) Or 16)
    Power = (Field - 1075)
  Else
    Power = -1074
  End If
  ReDim Mantissa.Limbs(0 To 3) As Long
  For Index = 0 To 3
    Mantissa.Limbs(Index) = Parts(Index)
  Next Index
  Mantissa.Count = 4
  TrimBig Mantissa
End Sub

'Rounds Mantissa * 2^Power (and a little more when Sticky: some part below its lowest bit) half to even to a
'Single (IsSingle) or Double, with IEEE's subnormal numbers below the smallest normal one, and writes it as
'FloatBits does, with its sign (Negative). Returns False when it is too large for the type.
Private Function PackFloat(ByVal Negative As Boolean, Mantissa As BigNumber, ByVal Power As Long, ByVal Sticky As Boolean, ByVal IsSingle As Boolean, ByRef Bits As String) As Boolean
  Dim Precision As Long
  Dim Lowest As Long
  Dim Highest As Long
  Dim Shift As Long
  Dim Divisor As BigNumber
  Dim Quotient As BigNumber
  Dim Rest As BigNumber
  Dim Comparison As Long

  If IsSingle Then
    Precision = 24
    Lowest = -149
    Highest = 127
  Else
    Precision = 53
    Lowest = -1074
    Highest = 1023
  End If
  BigCopy Quotient, Mantissa
  Shift = (BitLength(Mantissa) - Precision)
  If ((Power + Shift) < Lowest) Then Shift = (Lowest - Power)
  If (Shift > 0) Then
    BigSetSmall Divisor, 1
    BigShiftLeft Divisor, Shift
    BigSplit Mantissa, Shift, Quotient, Rest
    BigShiftLeft Rest, 1
    Comparison = BigCompare(Rest, Divisor)
    If ((Comparison > 0) Or ((Comparison = 0) And (Sticky Or IsOdd(Quotient)))) Then
      BigAddSmall Quotient, 1
      If (BitLength(Quotient) > Precision) Then
        BigShiftRightOne Quotient
        Shift = (Shift + 1)
      End If
    End If
    Power = (Power + Shift)
  End If
  If (Quotient.Count = 0) Then
    If Negative Then Bits = "0x8000000000000000" Else Bits = "0x0000000000000000"
    PackFloat = True
    Exit Function
  End If
  If ((BitLength(Quotient) + Power - 1) > Highest) Then Exit Function
  Bits = DoubleHex(Quotient, Power)
  If Negative Then Bits = FloatNegate(Bits)
  PackFloat = True
End Function

'Returns the value of a hex digit (0 to 9, A to F: Hex$ writes capitals).
Private Function HexDigitValue(ByVal Digit As String) As Long
  Dim Code As Long

  Code = AscW(Digit)
  If (Code >= 65) Then HexDigitValue = (Code - 55) Else HexDigitValue = (Code - 48)
End Function

'Returns a big number as decimal text ("0" for zero).
Private Function BigToDecimal(Number As BigNumber) As String
  Dim Value As BigNumber
  Dim Index As Long
  Dim Remainder As Long
  Dim Text As String

  BigCopy Value, Number
  If (Value.Count = 0) Then
    BigToDecimal = "0"
    Exit Function
  End If
  Do While (Value.Count > 0)
    Remainder = 0
    For Index = (Value.Count - 1) To 0 Step -1
      Remainder = ((Remainder * LIMB) + Value.Limbs(Index))
      Value.Limbs(Index) = (Remainder \ 10)
      Remainder = (Remainder Mod 10)
    Next Index
    TrimBig Value
    Text = CStr(Remainder) & Text
  Loop
  BigToDecimal = Text
End Function

'Splits a big number at bit Shift (above 0): Quotient is it divided by 2^Shift, Rest what is left (its lowest
'Shift bits).
Private Sub BigSplit(Number As BigNumber, ByVal Shift As Long, Quotient As BigNumber, Rest As BigNumber)
  Dim Whole As Long
  Dim Part As Long
  Dim Index As Long
  Dim Count As Long
  Dim Back As BigNumber

  Whole = (Shift \ 16)
  Part = (Shift Mod 16)
  Count = (Number.Count - Whole)
  If (Count <= 0) Then
    BigSetSmall Quotient, 0
    BigCopy Rest, Number
    Exit Sub
  End If
  ReDim Quotient.Limbs(0 To (Count - 1)) As Long
  For Index = 0 To (Count - 1)
    Quotient.Limbs(Index) = (Number.Limbs(Index + Whole) \ PowerOfTwo(Part))
    If ((Index + Whole + 1) < Number.Count) Then
      Quotient.Limbs(Index) = (Quotient.Limbs(Index) Or ((Number.Limbs(Index + Whole + 1) And (PowerOfTwo(Part) - 1)) * PowerOfTwo(16 - Part)))
    End If
  Next Index
  Quotient.Count = Count
  TrimBig Quotient
  BigCopy Back, Quotient
  BigShiftLeft Back, Shift
  BigCopy Rest, Number
  BigSubtract Rest, Back
End Sub

'Adds B to A.
Private Sub BigAdd(A As BigNumber, B As BigNumber)
  Dim Index As Long
  Dim Carry As Long
  Dim Value As Long
  Dim Count As Long

  Count = A.Count
  If (B.Count > Count) Then Count = B.Count
  BigReserve A, (Count + 1)
  For Index = A.Count To Count
    A.Limbs(Index) = 0
  Next Index
  For Index = 0 To (Count - 1)
    Value = (A.Limbs(Index) + Carry)
    If (Index < B.Count) Then Value = (Value + B.Limbs(Index))
    A.Limbs(Index) = (Value And (LIMB - 1))
    Carry = (Value \ LIMB)
  Next Index
  A.Limbs(Count) = Carry
  A.Count = (Count + 1)
  TrimBig A
End Sub

'Sets Product to A * B: each 16-bit limb of B as two bytes, so every step fits a Long.
Private Sub BigMultiply(A As BigNumber, B As BigNumber, Product As BigNumber)
  Dim Index As Long
  Dim Part As BigNumber

  BigSetSmall Product, 0
  For Index = 0 To (B.Count - 1)
    BigCopy Part, A
    BigMultiplySmall Part, (B.Limbs(Index) And 255)
    BigShiftLeft Part, (Index * 16)
    BigAdd Product, Part
    BigCopy Part, A
    BigMultiplySmall Part, (B.Limbs(Index) \ 256)
    BigShiftLeft Part, ((Index * 16) + 8)
    BigAdd Product, Part
  Next Index
End Sub

'Sets a big number to a small one (0 to 65535).
Private Sub BigSetSmall(Number As BigNumber, ByVal Value As Long)
  ReDim Number.Limbs(0 To 0) As Long
  Number.Limbs(0) = Value
  If (Value = 0) Then Number.Count = 0 Else Number.Count = 1
End Sub

'Reads decimal digits into a big number.
Private Sub BigFromDecimal(Number As BigNumber, ByVal Digits As String)
  Dim Index As Long

  BigSetSmall Number, 0
  For Index = 1 To Len(Digits)
    BigMultiplySmall Number, 10
    BigAddSmall Number, (AscW(Mid$(Digits, Index, 1)) - 48)
  Next Index
End Sub

'Copies a big number.
Private Sub BigCopy(Target As BigNumber, Source As BigNumber)
  Dim Index As Long

  If (Source.Count = 0) Then
    BigSetSmall Target, 0
    Exit Sub
  End If
  ReDim Target.Limbs(0 To (Source.Count - 1)) As Long
  For Index = 0 To (Source.Count - 1)
    Target.Limbs(Index) = Source.Limbs(Index)
  Next Index
  Target.Count = Source.Count
End Sub

'Makes room for Count limbs, keeping those there (the new ones are 0).
Private Sub BigReserve(Number As BigNumber, ByVal Count As Long)
  If (Count > (UBound(Number.Limbs) + 1)) Then ReDim Preserve Number.Limbs(0 To (Count + 7)) As Long
End Sub

'Multiplies a big number by a small one (0 to 32767).
Private Sub BigMultiplySmall(Number As BigNumber, ByVal Factor As Long)
  Dim Index As Long
  Dim Carry As Long
  Dim Value As Long

  For Index = 0 To (Number.Count - 1)
    Value = ((Number.Limbs(Index) * Factor) + Carry)
    Number.Limbs(Index) = (Value And (LIMB - 1))
    Carry = (Value \ LIMB)
  Next Index
  If (Carry > 0) Then
    BigReserve Number, (Number.Count + 1)
    Number.Limbs(Number.Count) = Carry
    Number.Count = (Number.Count + 1)
  End If
  If (Factor = 0) Then Number.Count = 0
End Sub

'Adds a small number (0 to 65535) to a big one.
Private Sub BigAddSmall(Number As BigNumber, ByVal Value As Long)
  Dim Index As Long

  Index = 0
  Do While (Value > 0)
    If (Index = Number.Count) Then
      BigReserve Number, (Number.Count + 1)
      Number.Limbs(Index) = 0
      Number.Count = (Number.Count + 1)
    End If
    Value = (Value + Number.Limbs(Index))
    Number.Limbs(Index) = (Value And (LIMB - 1))
    Value = (Value \ LIMB)
    Index = (Index + 1)
  Loop
End Sub

'Multiplies a big number by 2^Shift.
Private Sub BigShiftLeft(Number As BigNumber, ByVal Shift As Long)
  Dim Whole As Long
  Dim Part As Long
  Dim Index As Long
  Dim Carry As Long
  Dim Value As Long

  If ((Number.Count = 0) Or (Shift <= 0)) Then Exit Sub
  Whole = (Shift \ 16)
  Part = (Shift Mod 16)
  If (Whole > 0) Then
    BigReserve Number, (Number.Count + Whole)
    For Index = (Number.Count - 1) To 0 Step -1
      Number.Limbs(Index + Whole) = Number.Limbs(Index)
    Next Index
    For Index = 0 To (Whole - 1)
      Number.Limbs(Index) = 0
    Next Index
    Number.Count = (Number.Count + Whole)
  End If
  If (Part > 0) Then
    'At most 15 bits at a time, so a limb times 2^Part plus the carry fits a Long.
    For Index = 0 To (Number.Count - 1)
      Value = ((Number.Limbs(Index) * PowerOfTwo(Part)) + Carry)
      Number.Limbs(Index) = (Value And (LIMB - 1))
      Carry = (Value \ LIMB)
    Next Index
    If (Carry > 0) Then
      BigReserve Number, (Number.Count + 1)
      Number.Limbs(Number.Count) = Carry
      Number.Count = (Number.Count + 1)
    End If
  End If
End Sub

'Halves a big number, dropping the lowest bit.
Private Sub BigShiftRightOne(Number As BigNumber)
  Dim Index As Long

  For Index = 0 To (Number.Count - 1)
    Number.Limbs(Index) = (Number.Limbs(Index) \ 2)
    If (Index < (Number.Count - 1)) Then
      If ((Number.Limbs(Index + 1) And 1) <> 0) Then Number.Limbs(Index) = (Number.Limbs(Index) Or 32768)
    End If
  Next Index
  TrimBig Number
End Sub

'Drops the highest limbs that are 0.
Private Sub TrimBig(Number As BigNumber)
  Do While (Number.Count > 0)
    If (Number.Limbs(Number.Count - 1) <> 0) Then Exit Do
    Number.Count = (Number.Count - 1)
  Loop
End Sub

'Returns -1, 0 or 1 as A is below, equal to or above B.
Private Function BigCompare(A As BigNumber, B As BigNumber) As Long
  Dim Index As Long

  If (A.Count <> B.Count) Then
    If (A.Count < B.Count) Then BigCompare = -1 Else BigCompare = 1
    Exit Function
  End If
  For Index = (A.Count - 1) To 0 Step -1
    If (A.Limbs(Index) <> B.Limbs(Index)) Then
      If (A.Limbs(Index) < B.Limbs(Index)) Then BigCompare = -1 Else BigCompare = 1
      Exit Function
    End If
  Next Index
End Function

'Subtracts B from A (A is not below B).
Private Sub BigSubtract(A As BigNumber, B As BigNumber)
  Dim Index As Long
  Dim Borrow As Long
  Dim Value As Long

  For Index = 0 To (A.Count - 1)
    Value = (A.Limbs(Index) - Borrow)
    If (Index < B.Count) Then Value = (Value - B.Limbs(Index))
    If (Value < 0) Then
      Value = (Value + LIMB)
      Borrow = 1
    Else
      Borrow = 0
    End If
    A.Limbs(Index) = Value
  Next Index
  TrimBig A
End Sub

'Divides Top by Bottom (not zero): Quotient and Rest. The quotient is worked out a bit at a time, from the
'highest bit it can have.
Private Sub BigDivide(Top As BigNumber, Bottom As BigNumber, Quotient As BigNumber, Rest As BigNumber)
  Dim Shift As Long
  Dim Shifted As BigNumber

  BigSetSmall Quotient, 0
  BigCopy Rest, Top
  Shift = (BitLength(Top) - BitLength(Bottom))
  Do While (Shift >= 0)
    BigCopy Shifted, Bottom
    BigShiftLeft Shifted, Shift
    If (BigCompare(Rest, Shifted) >= 0) Then
      BigSubtract Rest, Shifted
      SetBit Quotient, Shift
    End If
    Shift = (Shift - 1)
  Loop
End Sub

'Sets bit Bit of a big number.
Private Sub SetBit(Number As BigNumber, ByVal Bit As Long)
  Dim Index As Long
  Dim Position As Long

  Position = (Bit \ 16)
  If (Position >= Number.Count) Then
    BigReserve Number, (Position + 1)
    For Index = Number.Count To Position
      Number.Limbs(Index) = 0
    Next Index
    Number.Count = (Position + 1)
  End If
  Number.Limbs(Position) = (Number.Limbs(Position) Or PowerOfTwo(Bit Mod 16))
End Sub

'Returns how many bits a big number has (0 for zero).
Private Function BitLength(Number As BigNumber) As Long
  Dim Value As Long

  If (Number.Count = 0) Then Exit Function
  Value = Number.Limbs(Number.Count - 1)
  BitLength = ((Number.Count - 1) * 16)
  Do While (Value > 0)
    BitLength = (BitLength + 1)
    Value = (Value \ 2)
  Loop
End Function

'Returns 2^Bits (0 to 15).
Private Function PowerOfTwo(ByVal Bits As Long) As Long
  Dim Index As Long

  PowerOfTwo = 1
  For Index = 1 To Bits
    PowerOfTwo = (PowerOfTwo * 2)
  Next Index
End Function

'Tells whether a big number is odd.
Private Function IsOdd(Number As BigNumber) As Boolean
  If (Number.Count > 0) Then IsOdd = ((Number.Limbs(0) And 1) <> 0)
End Function
